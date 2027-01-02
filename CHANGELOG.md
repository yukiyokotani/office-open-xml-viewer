# Changelog

All notable changes to @silurus/ooxml are documented here. The project follows
semantic versioning. While the major version is zero, minor releases may contain
explicitly documented breaking changes; patch releases remain compatible with
the corresponding minor release.

## 0.93.0 — unreleased

### New

- **Marks in Word files:** `createMarkSession()` on `DocxViewer` and
  `DocxScrollViewer` highlights places that the application names: a paragraph,
  by its `w14:paraId` or its place in the file, or a quote of its text. The
  session says which places were found, brings one into view and tells where it
  is on the screen. The text that a user selects or that find returns comes as
  such places as well: `places` in the selection context and `place` on a find
  match.
- **Marks in PowerPoint files:** `PptxViewer` and `PptxScrollViewer` have
  `createMarkSession()`, `places` and `place` too, for shapes and table cells.
- **Marks in Excel files:** `XlsxViewer` and `XlsxSheetViewer` have them for
  cells, ranges, whole rows and whole columns, named as in `{ sheet: 'Q3', ref: 'B2:D5' }`.
- **Ids from the file:** `docId` on `DocxDocument` and its model is the
  `w15:docId` of a Word file, and `slideId` on a PowerPoint slide is its
  `p:sldId` id, which stays with the slide when the deck is reordered.
- **PDF files from Node:** `toPdf()` on the DOCX and PPTX sessions of
  `@silurus/ooxml/node` writes a PDF file whose text can be selected and searched.
  It needs `skia-canvas` 4. DOC, PPT, ODT and ODP files work through their add-ons;
  there is no PDF output for XLSX. The README lists the limits.
- **Find several terms:** `findText()` of all six viewers also takes a list of
  terms. Each can have its own highlight color, `caseSensitive` and `wholeWord`.
  `wholeWord: true` skips matches inside a longer word.
- **Several searches at once:** `createFindSession()` adds a search with its own
  matches, highlights and position beside `findText()`.
- **Excel conditional formats:** formulas can name other sheets, and tables or their
  columns through defined names. More functions are evaluated, among them
  `INDIRECT`, `OFFSET`, `SUBTOTAL`, `TEXT` and `XLOOKUP` (exact match), and so are
  the formula rules that Excel 2010 and later store in an extension of the worksheet.
  The README lists what is not evaluated.
- **`skia-canvas` 4 in Node:** the project now tests with version 4 and advises it,
  with `gpu: false`. Version 2 still works. Version 4 measures
  and draws text and effects as a browser does, so lines can break elsewhere, and images
  that your tests compare to the pixel need renewing. The README has the steps.
- **Print settings of a worksheet:** `printSettings` on the worksheet model has
  the paper, scaling, margins, page breaks, headers and footers of the sheet.

### Changes to check when upgrading

- **`FindMatch.term`:** every match that `findText` returns now names the term
  that found it, and the field is required in the type. Code that builds a
  `FindMatch` itself, such as a test double, needs one more property: add
  `term: 0`.
- **Find across shapes and cells:** in Word and PowerPoint files a match no
  longer runs from one text into another: from one shape, text box or table
  cell into the next, or between a table and the text around it. Searching
  `totalcost` used to find the end of a box `Total` and the start of a box
  `cost`. PowerPoint table cells were kept apart already. Within one text a
  match can still run from one paragraph into the next.
- **Find in hidden sheets:** with `hiddenSheetMode: 'skip'`, find no longer
  matches hidden sheets, unless every sheet is hidden. Entering or leaving
  `'skip'` clears the current search. PowerPoint slides already worked so.
- **Clicks on Excel drawings:** with `enableElementSelection`, a click now finds what
  is drawn at that point, so `getSelectionContext()` and `onContextMenu` can name another
  element than before:
  - Inside a shape without fill and text, it finds what is below: another drawing
    or the cell. Only the outline of such a shape finds the shape.
  - Between the outline of a shape and the box around it, as at the corner of an ellipse,
    it finds what is there and no longer the shape.
  - Where charts, shapes and pictures overlap, it finds the one drawn on top. Charts used
    to come first, then shapes, then pictures.
- **PowerPoint text over a line wrap:** where a space did not fit at the end of
  a line, it was missing from the text, so a phrase over that wrap was not
  found and the two words were copied as one. The text run that ends the line
  now has the space, in `onTextRun` too; its width does not change.
  Such a phrase is still missed in stacked text and in lines with right-to-left
  text.

### Fixed

- **Word: line numbers that are turned off:** a section whose line numbers count by 0
  was drawn with a number beside every line. It now has none, as in Word (#3243,
  thanks to @isCopyman).
- **PowerPoint: find after a zoom:** at another zoom the text of a slide can wrap
  at other words. The highlights of find then lay on wrong words, and the next
  match could be lost. Matches now stay on their text, the active one too.
- **PowerPoint: find in right-to-left text:** a match that is a part of a
  right-to-left word was highlighted at the other end of the word.
- **PowerPoint: blank SmartArt:** a SmartArt graphic whose saved drawing holds no
  shape, as some producers write it, was drawn as nothing. Its text
  now shows as a list, as for SmartArt without a saved drawing (#3244, thanks to
  @isCopyman).
- **PowerPoint: SmartArt in nested groups and on layouts:** shapes in a group
  within a group of the saved drawing were missing. SmartArt on a slide layout
  showed its text as a list, or the drawing of another diagram, although it has a
  saved drawing. Text in a turned or flipped group could be out of place.
- **PowerPoint: WordArt effects and shrunk text in table cells:** PowerPoint
  ignored both in the table cells that we measured, one with the "Inflate" effect
  and one with text shrunk to 50 %. Such text is now flat and at its own size, and
  rows of horizontal text grow for it.
- **PowerPoint:** a shape filled with a cropped picture keeps the margin that an
  inset (`a:fillRect`) leaves on the cropped side. It used to show the cropped
  part of the picture there.
- **PowerPoint:** a placeholder whose slide, layout and master shapes all leave
  out the geometry has no outline, as in PowerPoint. Its text is unchanged.
- **Charts:** equal parts of a sunburst chart stand in the order of Excel, the
  last one first.
- **Charts:** the outline of a data table leaves out the empty corner above the
  series names, so it no longer crosses the lowest label of the value axis.
- **Charts:** data labels of a treemap, waterfall and other newer chart types
  without a separator of their own read `Q3, 92` instead of `Q3 92`.
- **Charts:** category names in the data labels of a 2-D column or bar chart
  follow the category axis where a series has a category list of its own.
- **Charts:** treemap labels stand as near to the edge of their tile as in
  Excel, so more of them fit on one line, and wrapped lines are centred.
- **Charts:** value labels of histogram and Pareto charts stand directly on
  their bars, as waterfall labels do.
- **Charts:** region maps draw the outline their series states around every
  region, which keeps a region with a white value visible.
- **Charts:** the side wall of 3-D pies and round columns no longer shows fine
  light lines between its facets.

### Word layout against Word's PDFs

- **Underlines and strikes:** in Chromium on Linux the lines of small text were up
  to four times too thick, and everywhere an underline moved down to clear letters
  such as g and p. It now lies where the font puts it, as in Word.
- **Line ends on a character grid:** the last character that exactly fills a line
  no longer moves to the next one because of a rounding error of the browser.
- **Keep with next:** a heading and the paragraph it is kept with now move to the
  next page together where a picture of that paragraph leaves no room for the
  text after it.
- **EMF pictures:** letters with authored distances keep their shape and stand at
  those distances, where they were stretched or squeezed. Text whose font is missing
  on the host is still fitted as a whole.
- **Text frames of an exact height:** borders and shading cover the whole frame and
  the side borders are drawn.
- **Text beside a bordered frame:** the distance starts at the border and not at the
  frame behind it.
- **Highlight on exact line heights:** it stays inside the line and no longer covers
  the letters of the line above.
- **Horizontal digits in vertical text:** digits set side by side stand upright in
  vertical text boxes too, and take the height of their line along the column
  there and in vertical sections. Vertical table cells stay as they were.
- **Table styles that clear the sides of a header:** the rule that the first column
  has beside the first header cell stays where the style clears only the ends of the row.
- **Double and triple table borders:** the lines join at the corners and crossings as in
  Word, and the cells between them are closed boxes.
- **Tables and the margin:** in documents of Word 2013 and later a table with side
  borders starts half a border further in, and its text keeps clear of the borders.
  Text that only just fitted a cell may wrap. Tables placed by an offset or at the
  left move as well.
- **Cells taller than a page:** the frame of a cell now encloses a nested row that runs
  past the end of the page.
- **Lists in right-to-left paragraphs:** bullets and numbers have the complex-script
  size.
- **VML shapes:** an outline that states no width is 0.75pt wide.
- **Dot leaders:** the dots of neighbouring lines, as in a table of contents, stand below
  each other.
- **Thin and thick paragraph borders:** their lines have the widths, gaps and order that
  Word gives them.

## 0.92.2 — 2027-01-02

Compatible patch release. No migration is required.

- **Security: crafted files:** a small crafted file could keep a page or a Node.js
  process busy for a very long time, through line breaks in chart labels, very long
  number formats, huge column counts and similar input. Such files are now read in a
  bounded time. Applications that open files from others should update. Thanks to
  @UMAR-YULDOSHEV (GHSA-2mcg-7x2j-8fxc) and @Premshay (GHSA-6xc3-7wqc-ccq6,
  GHSA-v7r2-f3fw-v839) for the reports.
- **New limits:** a number format longer than 1,024 characters is shown as General. A
  Word section has at most 45 columns, and a table row at most 1,000 grid columns.
- **Excel: drawings over frozen rows and columns:** the part of a picture, shape,
  chart or slicer over the frozen cells was not drawn, so a logo in a frozen
  header was missing. It now shows, and can be clicked (#3200, thanks to
  @hannnnn-l).
- **Excel and charts: minutes in date formats:** `m` and `mm` showed the month in
  formats with text between hours and minutes, such as `h"時"mm"分"`. They now show
  the minutes wherever Excel does.
- **Excel: turned objects:** shapes, pictures, connectors and groups turned by about a
  quarter turn were drawn with width and height exchanged and outside their cells.
- **XLS:** a workbook with a turned or grouped line without width or height now opens.
- **PowerPoint, Word and Excel:** a turned shape in a group that is stretched more in
  one direction now keeps the proportions that Office gives it.
- **PowerPoint:** tables in the seven Dark Style 1 styles now have the fills and rules
  that PowerPoint draws.
- **Word: documents that did not open:** a section that ends exactly at the page edge,
  and about 80 or more continuous sections with columns, no longer stop a document
  from opening. Documents with many such sections also open faster.
- **Word: text around drawings and tables:** text no longer runs over
  - a drawing of the header that body text is to wrap around,
  - a drawing of the same header or footer,
  - a table placed from the page or its margins in a section with columns,
  - a drawing on the same page that is anchored in a later section.
- **Word: drawings that cross the bottom of the page** were cut, and a text box could
  lose all its text. In documents of Word 2010 and earlier, and in vertical text,
  they are now raised as in Word.
- **Word: a table that may not overlap a text frame** stays on the page when neither the
  room above nor below the frame is large enough.
- **Word and ODT: ruby text and note numbers** now use the letter forms of their own
  language, for example Chinese forms in a Japanese document.

## 0.92.1 — 2027-01-01

Compatible patch release. No migration is required.

- **Excel: text in fraction formats:** a cell with a fraction format such as
  `# ?/?;(# ?/?)` showed the digits alone. The minus sign or parentheses of a
  negative number, currency signs and units now show, and the spacing of the
  fraction follows Excel (#3183).
- **Excel and charts: choice of the fraction:** `# ???/???` often showed a poor
  approximation, or none. Fractions now follow Excel's choice (#3183).
- **Excel and charts: negative numbers in formats with conditions:** a format
  such as `[<1000]0;[<1000000]0.0,"K";0.0,,"M"` showed negative numbers without
  their minus sign. The sign now shows or is left out as in Excel, and a cell
  that no section takes is filled with `#`.
- **Excel and charts: small negative numbers:** a number that rounds to zero,
  such as -0.25 under `#,##0`, showed `-0`. It now shows `0`, as in Excel.
- **OpenDocument spreadsheets:** a number format with a text style and one
  condition keeps the minus sign of the numbers the condition leaves out.
- **Excel: conditional formats** select the cells that Excel for Windows selects for more
  criteria of COUNTIF, SUMIF, AVERAGEIF and the functions with several criteria:
  `<>` with a number, comparisons without a value, TRUE and FALSE, `~`,
  percentages, grouped numbers and full-width digits.
- **Word: page number in a text box:** a `PAGE` field in a text box of the body
  now follows the first number and the format of its section.
- **Word and PowerPoint:** a page or slide size that is not positive, an unknown
  text direction, a negative border and a cell over billions of columns no longer
  keep a file from opening.
- **Excel data bars** whose shortest and longest bar are automatic, as they
  are by default since Excel 2010, are now drawn. Bars of negative values run
  left from an axis in their own colour, borders are drawn, and on a sheet that
  runs from right to left the bars do too.
- **Excel: large text in merged cells:** a row without a stated height now grows for
  the text size of cells merged within that row, such as a title merged over the
  columns of a table. It used to cut the text off at the top (#3193, #3194,
  thanks to @kenmueller).
- **Files whose main part has another name**, such as `word/document2.xml`, now
  open (#3180, thanks to @VVlasy).
- **Password-protected files on an HTTP page:** the error now says that decryption
  needs HTTPS or localhost, instead of naming an unsupported encryption scheme
  (#3188, thanks to @Yongseok-2).

## 0.92.0 — 2026-12-28

Minor release. It adds a heading outline for Word documents, cancellation of
`load()` with an `AbortSignal`, equations and picture reads in Node,
stand-alone rendering of EMF and WMF pictures, Word run effects, vertical text
in Excel shapes, more conditional-format formulas, and chart types that used to
show "Unsupported chart". Fallbacks for missing fonts are chosen from the font
data in the document. Word line breaking, line height, page ends and vertical
text, equations, the text and fills of slides, and the axes, legends and labels
of charts follow Office in more cases. More DOC, XLS and PPT files open. It
also contains the fixes of 0.91.1 and 0.91.2. Most applications need no code
change; read the next section before upgrading.

### Changes to check when upgrading

- **Pagination and line breaks:** Word documents can break lines and pages at
  other places than in 0.91, because of the font, line-breaking, line-height,
  page-end and table changes below. Update stored page numbers and image
  baselines.
- **Korean documents:** Word text whose East Asian language is Korean breaks
  its lines between words, at spaces and after dashes, and no longer between
  any two syllables, unless `w:wordWrap` is off. Hangul in a run of another
  language or of none also stays together (#2943).
- **Chart images:** most charts change in some detail, such as axis ranges and
  steps, legend and label positions, automatic colours or title places, and
  some charts without a title text now show an automatic title (#3018). Update
  image baselines that contain charts. 3-D charts change their place, size and
  angle (#3025).
- **Charts that leave out switches:** most switches that a chart does not
  state, such as `c:delete`, `c:varyColors` or, inside a stated `c:dLbls`,
  `c:showVal`, now count as on, as in Office, unless the file names an Office
  application with a version below 13 (Office 2007). Charts written by some
  programs, such as openpyxl 3.1.4 and later, can therefore show data labels or
  lose an axis, as they do in Excel. State the switch with `val="0"` to turn it
  off (#3028).
- **Slides:** text in preset shapes, text shrunk by autofit, two-colour
  gradients, tiled pictures and links change in many presentations. Update
  image baselines that contain slides. In the model, a shape whose picture fill
  is tiled or states no fill mode is now a `ShapeElement` with an image fill,
  and no longer a `PictureElement`. A slide that hides the background graphics
  no longer shows the shapes of its layout, nor lists them in the model
  (#3010).
- **Equations:** equations in all three formats change in size, spacing or
  place. Update image baselines that contain equations. In the model, `display`
  of an equation now says how it is drawn: it is true for an equation that
  stands alone in its Word paragraph or on its line in a PowerPoint or Excel
  shape, and in PowerPoint and Excel false beside text. In Word it stays true
  for every `m:oMathPara`. It used to say whether the file has an `m:oMathPara`
  (#3030, #3038, #3046).
- **Equation nodes in the model:** in an equation that mixes font sizes or
  colours, each object, such as a fraction or a root, now stands inside a node
  of kind `'group'` (`MathGroup`), at every level. A linear fraction, written
  a/b, is now a group that holds three groups, the numerator, a `/` and the
  denominator, instead of a `'fraction'` node. The type is not new, but the
  parser did not write it before. Code that reads equation nodes must also read
  the `items` of groups (#3008).
- **Shadows, glows and soft edges:** these effects change their size on the
  slides of PPTX, PPT and ODP files. In charts, shadows and soft edges change
  in all formats, and glows do not. Update image baselines that contain them
  (#3065).
- **Word final view:** without `showTrackedChanges`, a deleted paragraph mark
  now joins its paragraph with the next one, and deleted table rows and section
  breaks are gone. They used to leave empty lines, list numbers and blank rows.
  Pages, search, copied text, the outline and Markdown all follow this (#2827).
  Footnotes and endnotes take the number format, start and restart of the
  section that remains, and locations that the library reports, such as those
  of text runs, headings, comments and changes, still refer to the paragraphs
  of `document` (#3000, #3006).
- **Style separators in Word:** in the body text, a paragraph that ends in a
  style separator and the paragraph after it are now one paragraph on one line,
  also in `document`, so later paragraphs have a lower index. Framed
  paragraphs, a paragraph that ends a section and a following paragraph that
  starts a page stay apart. `getOutline()` and Markdown still keep each heading
  (#3020, #3021).
- **Lines without `c:smooth`:** a 2-D line or scatter series that leaves the
  element out is drawn as a curve, as in Office, and has `smooth: true` in the
  model. Files saved by Office 2007 and series with `c:smooth val="0"` keep
  straight segments (#2807).
- **Order of horizontal bars:** clustered horizontal bars start with the first
  series at the bottom of each category, and at the top only when the category
  axis is reversed (#2835).
- **Order of doughnut rings:** the first series is the innermost ring (#2912).
- **Numbers and dates that do not fit:** an Excel number, date or time that is
  wider than its cell shows `#`, as in Excel. The test now uses the digit width
  of the cell's own font, so some cells change between a value and `#`. Text
  callbacks and search still report the value (#2592, #2612, #2742).
- **Fonts without data in the document:** these defaults changed. CSV and TSV
  previews use the generic sans-serif fallback instead of Calibri. Excel cells
  that name no font use the workbook's default font, and text in Excel shapes
  that names none uses the font of the workbook theme (#3167). PowerPoint text
  that no font slot or theme resolves uses the generic sans-serif fallback.
  Word text whose Latin or complex-script font is left out by document defaults
  that are present (`w:rPrDefault`) uses Times New Roman. A font that is not
  installed, and for which the document records no family, pitch or PANOSE
  data, falls back to a sans-serif face, also when it is a serif or monospaced
  font; the `fonts` option supplies the real one. Pass `fonts` or install the
  fonts if a document must keep a certain face (#2496, #2502, #2853).
- **Line feeds in Excel cells:** a line feed breaks the line only when the cell
  has Wrap Text. Without it the value is painted on one line; `onTextRun`
  still reports the line feeds (#2607).
- **Pictures that cannot be decoded:** in a Word document, such a picture
  leaves its box empty instead of making `renderPage` reject. TIFF decode
  errors, resource limits and invalid effect data still reject (#2926). A
  picture that by itself is over the pixel or per-axis limit now also leaves
  its box empty in a Word document, a PowerPoint slide and an Excel sheet,
  instead of an `OoxmlDecodedImageLimitError` for the whole page (#3173). When
  the parser worker is lost, times out or crashes, the render of a slide or
  sheet that needs pictures from it now rejects, as that of a Word page already
  did, instead of painting without them (#2932).
- **Missing shared strings:** an Excel workbook whose declared shared-string
  table is missing sets `parseError` and `partFailures` instead of only showing
  blank cells (#2934).
- **Idle workers after `destroy()`:** the worker of a destroyed document can
  stay idle for up to 30 seconds for the next load, with at most two idle
  workers in all. Code or tests that expect the worker to be gone directly
  after `destroy()` need to allow for this (#2556).
- **Node, TypeScript:** `openDocxDocument` can now also be called without a
  canvas factory and no longer throws a `TypeError` then. A wrapper typed as
  `typeof openDocxDocument` must accept both call forms (#2507).
  `DocxDocumentSession` has the new required method `getOutline()`. TypeScript
  code that implements the type itself, such as a test double, must add it
  (#2999).
- **Custom line-breaking characters:** `DocSettings.noLineBreaksBefore` and
  `noLineBreaksAfter` are deprecated. Use `DocSettings.kinsokuCustomTables`
  (type `DocKinsokuCustomTables`), which keeps each set with its language as a
  `DocKinsokuCustomTable` (#2669).
- **Chart models:** for code that reads or builds a `ChartModel`, the parser
  now applies the linear Chart Colors methods (`withinLinear`, `acrossLinear`
  and their reversed forms). `chartexColorPalette` holds the resulting colour
  of each object, and the renderer no longer reads `chartexColorStyleMethod`.
  Parse stored or self-built models again, or give them the resolved colours
  (#2731).
- **Chart dates and labels beyond the axis:** in Word and PowerPoint files, a
  chart without `c:date1904` counts its dates from 1904, unless Office 2007
  saved the file; its dates move by four years and a day. Charts in a workbook
  always use the date system of the workbook. Data labels of values beyond the
  range of the axis are shown, unless `c:showDLblsOverMax` is off or Office
  2007 saved the file (#2732, #2743, #2764).
- **Comment marks in the Word model:** where a paragraph is split at a page or
  column break, `commentMarks` of each piece holds only the marks of that
  piece, with run indices of that piece. Every piece used to hold all marks
  with the indices of the whole paragraph (#3000).
- **ODF and legacy readers that cannot start:** when the browser cannot create
  the WebAssembly instance, for example because too many documents are open,
  DOC, XLS, PPT and OpenDocument sources now reject with the browser's own
  error, often a `RangeError`, as DOCX, XLSX and PPTX files do. The error used
  to have the code `parser-crashed`, which now stands only for a crash of the
  parser. Every open document holds its own WebAssembly memory until
  `destroy()` (#3050).
- **Legacy file detection:** DOC, XLS and PPT files are recognised by the
  streams directly under the root of the file, without regard to case. An
  embedded object of another type no longer hides the type of the file. An
  input that is no longer claimed reports `legacy-binary-format` or
  `not-ooxml` instead of a companion error (#2540).

### Added

- **Word heading outline:** `DocxDocument.getOutline()` lists the body headings
  with level, text and page as `DocxOutlineEntry` items, in main and worker
  mode. The Node session that `openDocxDocument` returns with a canvas factory
  has the same method. Thanks to @samli-jolli for the contribution this builds
  on (#2355, #2506, #2999).
- **Cancelling a load:** `DocxDocument.load`, `PptxPresentation.load` and
  `XlsxWorkbook.load` accept `signal` (type `LoadSignalOptions`). An abort
  before `load()` settles releases the fetch and the worker and rejects with an
  `AbortError`; with `progressiveLayout` the signal applies until the first
  pages are published. Use `destroy()` afterwards (#2674, #2678).
- **Equations in Node:** `openDocxDocument`, `openPptxPresentation` and
  `renderSlideNode` take the optional `math` engine of `@silurus/ooxml/math`.
  It needs a global `Path2D` from the canvas package (#2733).
- **Pictures in Node without a canvas:** `openDocxDocument` without a canvas
  factory returns a `DocxPictureSession` with `getImage`, `resourceUsage` and
  `close`, for DOCX, DOC and ODT. This form takes the session options,
  `legacyDoc` and `odt`; options that only layout and rendering read, such as
  `math` and `currentDate`, are a type error there. XLS sessions without a
  factory now keep pictures anchored to cells. Thanks to @samli-jolli for the
  contribution this builds on (#2356, #2507, #2999).
- **Stand-alone EMF and WMF pictures:** the new entry `@silurus/ooxml/metafile`
  renders the bytes of an EMF or WMF picture to a bitmap, in browsers and, with
  the canvas shims of `@silurus/ooxml/node`, in Node. A target size that is not
  a positive finite number rejects with a `RangeError`, and a picture whose
  records exceed a processing limit with an `OoxmlDecodedImageLimitError`. The
  entry exports this error with its guard `isOoxmlDecodedImageLimitError`, and
  the types `MetafileRenderer` and `MetafileRenderOptions`. In Node the result
  is a canvas of the package behind the shims, and its `close()` frees nothing.
  Documents draw such pictures without it. Thanks to @samli-jolli (#2676,
  #2677, #2876, #2999, #3170).
- **Mixed area, column and line charts:** the groups combine in any order, on
  the primary or secondary value axis, clustered, stacked or percent-stacked
  (#2739).
- **Horizontal bars on a secondary axis:** charts whose horizontal bars use two
  pairs of axes are drawn, except with date axes (#2825). Lines and areas over
  horizontal bars stand where Office draws them (#2749, #2758, #2805).
- **Columns on two visible category axes:** such charts are drawn, also with a
  line on either pair of axes, unless the second category axis is a date axis
  or reversed (#2859, #2872, #2892, #2896, #2908).
- **Combination charts with a deleted second date axis:** such charts are
  drawn; the group of the deleted axis stands on the dates of the first axis
  (#3100).
- **Radar data labels:** radar charts draw their data labels (#2834).
- **Trendline equations:** exponential, logarithmic, power and polynomial
  trendlines show their equation and R², and exponential and polynomial ones
  follow a set intercept. Trendlines are drawn on date axes and in plain area
  and stock charts, and forward and backward periods widen the category axis
  (#2822, #2829).
- **Letter spacing of chart titles:** the spacing of a title is drawn in Word,
  PowerPoint and Excel files, also where the defaults of its paragraph or of
  the chart state it. In the model it is the optional field
  `ChartTextRun.letterSpacing` (#3107).
- **Date axes in charts:** an automatic category axis over dates becomes a date
  axis (#2906), and automatic units, crossings, ticks and bounds follow Office
  (#2709, #2828, #2889, #2901, #2918).
- **Word run effects:** outline, shadow, emboss and imprint are rendered, and
  runs carry them as `effects` (`DocxRunEffects`) (#2453, #2513).
- **Word horizontal rules:** the lines of Insert > Horizontal Line and of
  converted HTML documents are rendered (#2601).
- **Word clearing breaks:** `w:br` with `w:clear` continues the text below or
  beside floating objects as its value says (#2600).
- **Word line-start punctuation:** `w:topLinePunct` compresses a full-width
  opening mark at the start of a line (#2630, #2917, #2923).
- **Vertical text in shapes:** Excel shapes render `vert`, `vert270`, `eaVert`
  and `mongolianVert` text, and PowerPoint renders `mongolianVert` (#2532,
  #2535, #2536, #2539).
- **Lists in Excel shapes:** text in shapes shows its bullets and numbers with
  their colour, size and font, on all levels. Margins, alignment and text
  defaults also come from the list styles of the shape. Pictures as bullets are
  not drawn. In the model, a paragraph has the new optional field
  `ShapeParagraph.bullet` (#3109). All number schemes of the format are drawn
  (#3157).
- **Excel conditional-format formulas:** many more are evaluated from the
  cached cell values: lookup functions such as MATCH, INDEX and VLOOKUP;
  SUMPRODUCT, RANK, PERCENTILE, COUNTIFS, SUMIFS and related functions; date
  functions such as EDATE, NETWORKDAYS and WEEKNUM, and the date rules; whole
  columns, `^`, `%` and element-wise arrays; and formulas as thresholds and as
  operands of "cell value" rules. Dates follow the workbook's 1900 or 1904 date
  system. COUNTIF, SUMIF and AVERAGEIF take a text such as `007` as the number
  that it spells when they test for equality, and compare `>` and `<` only with
  cells of the same type, as Excel does. A rule that cannot be evaluated does not
  apply its format; the README lists what is not covered (#1547, #2516, #2528,
  #2695, #2804, #2880).
- **Type names in Excel models:** `@silurus/ooxml/xlsx` exports the types
  `Bullet`, for the list marker in `ShapeParagraph.bullet`, and
  `DrawingAnchorTag`, for the anchor kind in `anchorTag` (#3170).
- **Model fields:** all are optional.
  - Word: `DocParagraph.topLinePunct` and `continuesParagraph`;
    `DocSettings.kinsokuCustomTables` and `eastAsiaLanguage`.
  - PowerPoint: `PictureElement.textShape` and
    `ShapeElement.custGeomTextRect`.
  - Excel: `CellFont.family`, `RunFont.charset` and `family`,
    `ShapeTextRun.fontCharset`, `Worksheet.defaultFontFamilyClass` and
    `defaultFontCharset`, and `explicitBreaks` on text cell values.
  - Excel shapes: `ShapeText.vertOverflow` and `horzOverflow`, and `fontSize`
    on a break in `ShapeTextRun`. `DrawingAnchorTag` has the new value
    `'absoluteAnchor'`; TypeScript code that handles every value of the type
    needs a case for it (#3066).
  - Charts: `titleOverlay`, `counterClockwise`, `firstAreaInFront`,
    `catAxisAutoType` and `SecondaryValueAxis.autoType`.

### Changed

- **Font fallbacks and metrics:** the fallback for a missing font is chosen
  from the family, pitch, character set and PANOSE data that the document gives
  for it. The built-in table of metrics for certain families is removed: line
  heights, widths and decorations come from the face that is drawn and from the
  document, with the two exceptions below. The table of substitute fonts, such
  as Carlito for Calibri, is unchanged. Pages set in a font that is neither
  installed nor served can paginate differently (#2496, #2502, #2512, #2590).
- **Missing East Asian fonts in Word:** when a Chinese, Japanese or Korean font
  of the document is neither installed nor served, its single line is 1.3 times
  the font size, whichever font draws the text. This is the height that MS
  Mincho and MS Gothic have in Word; Yu Mincho, Yu Gothic and Meiryo have
  higher lines there, so lines of these fonts come out lower when they are
  missing. This also holds for a font served as a declared substitute. An
  installed alternate font keeps the line of its own face (#2960, #2971,
  #2976).
- **Symbol fonts in Word:** where the host has no symbol-encoded Symbol,
  Wingdings, Wingdings 2, Wingdings 3 or Webdings, text and bullets in these
  fonts are drawn with Unicode characters of another font. Their lines now take
  the height of the symbol font. The library holds the ascent and descent of
  these five fonts for this (#2974).
- **Latin fallback face:** in PowerPoint files, Latin text of a missing font
  names Arial, Times New Roman or Courier New, by the class of the font, before
  the browser's generic font, as the other formats already did. In a browser
  set to Japanese it is no longer drawn in a Japanese face (#2726).
- **Word fonts by alternate name:** an unavailable font is looked up by its
  `w:altName` names (#2546).
- **Tracked changes in Word:** with `showTrackedChanges`, inserted and deleted
  text takes the author's colour, not only its line. Moved text whose source
  and destination are paired by name is green with double lines. Authors take
  their colours in order of appearance; after 13 authors the colours start
  again. The number of an inserted paragraph is marked. Thanks to @wadimk for
  the contribution of the double lines (#2680, #2682, #2723).
- **Automatic chart colours:** from six series or points on, the accent colours
  are varied in lightness as in Office; the parser no longer writes
  `fillSemanticFallbackIndices` and `lineSemanticFallbackIndices` (#2904).
  Outside pie and doughnut charts, `c:varyColors` colours single points only
  when the chart has one series (#2912). The "Monochromatic" palettes apply to
  chart extensions (#2731).
- **Chart legends, titles and labels:** legends, titles, axis labels and data
  labels of 2-D charts take the places, spacing and wrapping of Office (#2750,
  #2756, #2762, #2768, #2777, #2783, #2789, #2792, #2794, #2799, #2851, #2864,
  #2922).

### Performance

The times and memory below compare 0.91.2 with this release on generated files,
as medians in headless Chromium on Linux.

- **Opening:** a Word document with 50 pages of text opens in 4.82 instead of
  5.59 seconds, and drawing all its pages takes 764 instead of 899 ms. A
  workbook with 45,000 rows of five numbers opens in 239 instead of 290 ms, and
  a presentation with 100 slides in 261 instead of 321 ms.
- **Reloading:** a load can reuse the worker of a destroyed document, which
  saves starting a worker and compiling WebAssembly (#2529, #2556). Opened again
  directly after it was destroyed, the same Word document takes 3.93 instead of
  5.21 seconds and the same presentation 136 instead of 283 ms. DOC, XLS, PPT
  and OpenDocument files gain less or nothing. When a Word document is loaded
  again after an edit, most unchanged text paragraphs reuse their measurements
  for up to 30 seconds after the previous document is destroyed (#2725, #2755,
  #2888, #2969, #2989). A Word reload in main mode with `progressiveLayout` no
  longer waits for the previous document to finish its layout (#2544, #2597).
- **Slower than in 0.91.2:**
  - A Word document with a REF or PAGEREF field in every paragraph opens in 2.02
    instead of 1.59 seconds, because the page numbers are now computed (#3082).
  - A DOC file whose notes restart on each page opens in 12.7 instead of 5.2
    seconds. The numbers of its notes used to be wrong (#3068).
  - The first drawing of four pages with 200 equations takes 120 instead of 71
    ms; the document itself opens faster (see Equations).
  - Glows and soft edges take longer, because they are drawn as PowerPoint draws
    them (#3065): about 15 instead of 7 ms for a slide with twelve glows, and
    100 instead of 61 ms to draw a slide with 120 soft edges again.
- **Word layout:** tables without fields, notes or anchors are laid out once
  when the pages of a document need several passes, table layouts are copied
  less often, and European and Cyrillic text is segmented faster (#2703,
  #2704). Thanks to @azarenkovg for contributions to this (#2670, #2671,
  #2672). Very long words and unbroken chains of text no longer take time that
  grows with the square of their length (#2665, #2681, #2738).
- **Equations:** the picture of an equation is drawn with less work, and equal
  equations of a slide or sheet share one picture. A Word document converts and
  draws equal equations once (#3017, #3053). A document with 200 equations opens
  in 1.44 instead of 2.14 seconds.
- **Word documents with many footnotes:** a note is laid out once for each
  width, no longer for every page, and the search for the space of the notes
  does not repeat layouts. Documents with several columns gain most: one with 400
  footnotes in two columns opens in 13.6 instead of 20.0 seconds (#3058).
- **Paragraphs kept with the next one:** a paragraph that is tried on a page and
  then placed at the same position is measured once. Rounding could make it
  count as two positions (#3060).
- **Vertical text in Word:** the characters of vertical text are measured once
  per font and format instead of for every line and table that is tried, in
  browsers and in Node (#2973, #2979).
- **Excel charts:** a workbook with 30 charts opens in 240 instead of 379 ms, and
  switching to a sheet whose charts read other sheets is faster (#2138, #2509,
  #2729).
- **Excel cells:** painting a sheet builds each cell font once, measures fewer
  numbers and skips the right-to-left pass for texts that do not need it
  (#2987). Some sheets with charts take a little longer to repaint after a zoom.
  Rows without a stated height in a sheet with its own default height are now
  measured, once (#3028).
- **PPT pictures:** pictures with outlines are drawn in 85 instead of 171 ms in
  a test file.
- **Excel search and narrow Word columns:** searching a workbook with many
  number formats, showing many matches, and laying out Word tables with many
  narrow columns take less time (#3094).
- **Measuring with the drawn fonts:** without the built-in font metrics (see
  Changed), documents need more text measurements. To limit them, the text of
  slides, charts and Word documents is measured in whole runs instead of single
  characters, and the results are kept. The alternate font names of a Word
  document are requested together with its other fonts. With a font source, a
  document whose missing font names an alternate can load one more web font
  than before, so its first page can appear a little later (#2546, #2569,
  #2736, #2986, #2989, #2991).
- **Memory:** an open Word document keeps about 2 to 14 MB more, so that it opens
  again faster, and its kept measurements stay in memory for a while after
  `destroy()` (see Reloading). In Node, peak memory is lower.
- **Parsing:** Word, PowerPoint and ODP files are parsed a little faster (#3121).
- **Download size:** with gzip, the PowerPoint entry goes from 333 to 321 KiB,
  because the built-in font metrics are gone (#2512). New features outweigh that
  in the Excel entry, which grows from 338 to 344 KiB, the Word entry, from 652
  to 751 KiB, and the Node entry, from 672 to 771 KiB. The chart renderer, which
  loads on demand, grows from 121 to 150 KiB. The PowerPoint parser is about 7%
  and the Excel parser about 4% smaller (#2987, #2988, #3121), and the Word
  parser about 1% larger. The readers for ODP, ODS, ODT and PPT files are 23%,
  19%, 7% and 7% smaller. The npm package grows from 7.41 to 7.66 MB. The
  bundle-size page of the site has all numbers.

### Fixed: Word

- **Documents that did not open:** a document with a "next column" section
  followed by a continuous section on the same page opens; it used to fail with
  a `RangeError` (#2967). A tracked deletion that holds an inline drawing, or a
  text box in a footnote or endnote, no longer stops a document from opening
  (#3006). Documents also open when a table lies over the footnotes of the next
  column (#3013).
- **Line breaking:** the characters that cannot start or end a line follow
  tables per East Asian language and also apply across spaces (#2669). Lines do
  not break beside a no-break space or another no-break character (#2663,
  #2681). Breaks at hyphens and dashes depend on the compatibility settings
  (#2675). A change of colour, highlight or underline inside a word no longer
  affects breaks, kerning or justification (#2679), and no break is taken
  beside a curly quotation mark or before an ellipsis inside a word (#2570). A
  word of several runs that is wider than the line is broken instead of running
  past the margin (#2664), and very long condensed words no longer fail
  (#2662). Long URLs break only after hyphens, as other text does, and no
  longer after `/`, `?` or `&` (#3015). A `w:br` that stands directly in a
  paragraph, as some programs write it, breaks the line (#3015, #3020). With
  `w:wordWrap` off, Latin words break at any character. In compatibility mode
  15, a justified line can keep a hyphenated word up to one of its hyphens
  (#3024).
- **Fitting text to the line:** which spaces and full-width marks give way for
  the last word of a line, and in which order, follows the compatibility mode,
  the alignment, `w:kern` and the default East Asian font (#2557, #2629, #2724,
  #2747, #2773, #2775, #2778, #2787, #2793, #2821, #2831, #2869, #2903).
  Justified lines widen their spaces before other gaps (#2836, #2874, #2913,
  #2940). Closing marks can hang past the line end (#2791, #2814, #2832), also,
  below compatibility mode 15 and with an East Asian font as the default East
  Asian font of the document, the full stop or comma of a word with an accented
  letter or a curly apostrophe, which used to move to the next line (#3039).
  The full stop or comma of a Latin word can also hang in two more cases. Below
  mode 15 it hangs where compressed punctuation makes the room; on lines with
  only Latin text this needs such a default font. In mode 15, with such a
  default font, it hangs in a justified line whose narrowed spaces make the
  room. Below mode 15, spaces also give way on a `linesAndChars` grid, on lines
  with only Latin text again with such a default font (#3047). Lines end inside
  symbols of an East Asian font (#2812). The full stop, comma and middle dot of
  Korean text keep their width in justified lines (#2943). In a justified line
  with a tab, spaces before the last tab are no longer narrowed to fit another
  word, so the line ends as in Word and the text after the tab stays at its
  stop (#3001).
- **Lines wider than their space:** a centred or right-aligned line that is
  wider than its space, for example with a wide picture, starts at the edge of
  the text and runs out at its end only, as in Word. It used to run out at both
  sides or at the start. Right-to-left lines are unchanged (#3097).
- **Distributed lines of one character:** below compatibility mode 15, a
  distributed line that holds one character is centred. The character used to
  stand at the start of the line (#3098).
- **Spaces between scripts:** the automatic gap between East Asian and Latin
  text takes its width from the character before it (#2873, #2916). With
  `w:balanceSingleByteDoubleByteWidth`, a single space beside East Asian text
  is half a cell wide (#2808), and run spacing counts twice after a
  double-width character (#2623).
- **Line height:** lines on a document grid, lines with `atLeast` or
  proportional spacing, with raised or lowered text, with tabs, with floating
  anchors or with only a break take Word's height (#2684, #2707, #2782, #2800,
  #2816, #2843, #2844, #2850, #2924). Spaces no longer make a line higher than
  its text or its inline pictures, and superscript and subscript count with the
  full size of their run (#2981). One character that a font lacks no longer
  changes the height of the other lines of its run (#2956). A list label that
  is taller than its text raises its line on a document grid too (#2962). Web
  fonts split into Unicode ranges and East Asian fonts that the document does
  not describe are measured (#2776, #2788). Lines that mix Arabic, Hebrew, Thai
  or Devanagari with other scripts are measured with the fonts that draw them
  (#2523, #2526). Text with ideographic spaces keeps its line height in Chrome
  159 (#2858). Lines in fonts that the page or a font source loads are measured
  more exactly, so that a full page does not lose its last line to rounding
  (#3014). A `w:line` value with decimals is read. A line multiple such as 1.5
  no longer multiplies the height of an inline chart, and lines that hold only
  a thin drawing group keep their height (#3015). The line of an equation takes
  its height from the equation and its math font, as in Word (#3008). Below
  compatibility mode 15, `w:noLeading` leaves the line gap of the font out of
  the line height, also in DOC files (#3023). Lines with a VML horizontal rule
  take Word's height (#3024).
- **Character grid:** the cells of `snapToChars` and balanced `linesAndChars`
  grids take Word's widths, also in text boxes (#2830, #2845, #2915) and with
  web fonts that are loaded in parts (#2980).
- **Character grid in headers and footers:** the character grid of a section no
  longer changes the spacing of its headers and footers, as in Word.
  Right-aligned lines there stand at the margin again (#3069).
- **Line ends on a document grid:** one closing mark can hang past the end of a
  line, but no longer a pair such as `。）`. Spaces after a full line stay on
  that line instead of starting a new one. They are underlined, struck through
  or shaded only where the document asks for underlined trailing spaces
  (#3093).
- **Tabs, borders and decoration:** tabs whose stop lies at or past the end of
  the line are placed as in Word (#2887). Paragraph borders and fills end where
  Word ends them, and the space between two paragraphs of one box is painted
  (#2823, #2867). Backgrounds, strikes, thick underlines, raised text and
  change bars are corrected (#2689, #2710). Text of automatic colour turns
  white only on darker cell and paragraph shading than before (#3032).
- **Tabs beside pictures and text boxes:** in compatibility mode 15, a tab in
  the gap beside a floating object moves on together with the word after it
  when the gap cannot hold both. The text used to be squeezed into the
  following lines, which pushed the page down. In all modes, an anchored object
  before a tab no longer moves the tab to a line of its own (#3116).
- **Page ends:** the last line of a page or column is kept when only its extra
  line spacing or the free space of its grid cell does not fit, on pages
  without footnotes, also above a tall footer and in vertical sections (#2656,
  #2952, #2958, #2964). A paragraph with "keep with next" that does not fit is
  divided between the pages instead of moving whole with the paragraphs before
  it (#2949). In a document without a default paragraph style, as some programs
  generate them, a single line of a paragraph can stand alone at the end or
  start of a page, as in Word (#2983). An outline level alone no longer keeps a
  paragraph with the next one (#3015). An empty paragraph at the end of a
  document no longer opens an extra page where Word has none, and a floating
  object after the last page break of a paragraph stays on the page before the
  break (#3020). The first line of a paragraph with contextual spacing is no
  longer drawn over the last line of a full page. Paragraphs kept together that
  are longer than a page start on a new page and then fill the pages (#3029).
  The space after the last paragraph of a page must fit above the footnotes: in
  compatibility mode 15 above all footnotes of the page, before that only where
  the last lines of the paragraph, which stay together, refer to a footnote
  (#3032). An empty last paragraph of a section stays on the full page and no
  longer opens a page of its own, also with "keep with next", on a page with a
  footnote and before odd-page and even-page sections (#3034).
- **Spacing at the top of pages and sections:** a paragraph with inline
  pictures that moves to a new page starts at the top of the page, as text
  does. The space before the first paragraph of a continuous or next-page
  section, or of a column that starts in the middle of a page, is reduced by
  the space after the paragraph before it. The same applies to a paragraph with
  "page break before" where Word keeps its space before (#3033).
- **Pagination:** blank pages before odd-page and even-page sections follow the
  displayed page numbers (#2658). A paragraph with only a page break, or with
  spaces before one, takes the line it needs (#2617, #2661), and a paragraph
  continues correctly after a page or column break inside it (#2824). An
  equation, an underlined tab or a tab with a leader that stands alone before
  or after such a break no longer disappears (#3000). A section mark no longer
  opens an extra page or fails on a full page (#2564, #2566, #2572, #2683,
  #2885). A next-column section with another column count starts on the next
  page instead of dropping the rest of the document (#2620, #2641).
- **Sections that end with a floating drawing:** below compatibility mode 15, a
  paragraph that ends a section and holds only floating drawings takes no line
  before a continuous section. The next section starts in its place, as in
  Word, so a document can have fewer pages (#3081).
- **Empty paragraphs between sections:** an empty paragraph that is all its
  section shows keeps its line before a continuous section. In compatibility
  mode 15, so does an empty paragraph that ends a section below a table. The
  text after it used to stand one line too high, so a document can have one
  page more. Where the page has no room left, the paragraph still ends that
  page and the next section starts on the next one (#3102).
- **Tables across pages:** rows, header rows, merged cells and nested tables
  are split, moved, kept whole or cut according to the compatibility mode, and
  no longer fail to lay out (#2500, #2504, #2605, #2608, #2614, #2615, #2640,
  #2644, #2723, #2802, #2820, #2838, #2847, #2852, #2894, #2914, #2920). Header
  rows of a nested table are not repeated (#2611), and a repeated header row
  keeps the page number of its first page (#2606). Before compatibility mode
  15, a single line of a paragraph can stand alone where a table row is
  divided, except in header rows (#3020). A repeated header row that does not
  fit at the end of a page starts whole on the next page (#3026).
- **Minimum height of divided table rows:** each part of a row that is divided
  between pages has at least the minimum height that the file states. The parts
  after the first used to be as high as their content, so what follows the
  table stood too high. Rows with footnotes are laid out as before (#3125).
- **Tables in balanced columns:** before a continuous section, the rows of a
  table are divided over the columns as in Word in more cases. The first
  columns used to hold too few rows and the last one too many (#3144).
- **Tall rows of floating tables:** a row of a floating table that is taller
  than a page continues on the next pages. Its lines used to be printed twice
  or lost. A row that Word keeps whole moves to the next page and, as in Word,
  loses the lines that do not fit there: before compatibility mode 15 a row
  with `w:cantSplit`, a minimum height or an exact height, and in mode 15 only
  one with an exact height (#3083).
- **Merged cells of floating tables:** a floating table whose merged cells do
  not fit on the page is cut between its rows, like a table in the text. It
  used to move to the next page as a whole. In compatibility mode 15, "Allow
  row to break across pages" has no effect in a floating table, as in Word
  (#3084).
- **Cells with nested floating tables:** a paragraph beside a nested floating
  table goes on correctly on the next page. Some of these documents did not
  open, and in others lines of the paragraph were lost. Paragraphs in cells
  whose page number fields change their length from page to page go on correctly
  as well (#3150).
- **Tables that continue in a column of another width:** the text of a cell goes
  on where it was cut, in lines of the new width, also right-to-left text. Words
  used to be lost or printed twice, or the document did not open (#3165, #3168).
- **Floating tables placed from the margin or the page:** in sections with
  several columns, a table that does not fit on the page continues on the next
  page. Its parts used to be printed over one another. Such documents can have
  more pages (#3165).
- **Documents with values out of range:** a reference to a footnote that the
  file does not hold, margins or columns beyond the edge of the page, negative
  space after a paragraph, negative frame sizes, a drawing without a position,
  and a group of drawings without a width or height no longer keep a document
  from opening. In all formats, neither does a corner limit of 0 of a line
  (#3158, #3165).
- **Floating tables that move to the next page:** a floating table of which no
  row fits on the page keeps its distance from its paragraph on the next page.
  It used to start at the top of the text there (#3085).
- **Table widths and cells:** grid columns without a width take the width the
  table leaves (#2559), a table wider than the text keeps its width (#2863),
  and AutoFit columns measure tabs, indents, lists and marks beside words
  (#2779, #2895). Rows that repeat the properties of the table lay out (#2861).
  `w:contextualSpacing` applies across cell edges (#2795), and before
  compatibility mode 15, documents that ask for it with
  `w:allowSpaceOfSameStyleInTable` keep the space between paragraphs of one
  style in cells (#2948). Rotated cells take Word's row and column sizes and
  keep their pictures upright (#2685, #2746, #2770, #2772). The minimum height
  of a row applies inside its cell margins, so rows with such margins are
  higher. Before compatibility mode 15, a table whose cells state a start
  margin hangs into the page margin as it does with a left margin (#3013).
  Double, triple and thin/thick borders take the room of all their lines, and
  corner cells take the borders that the table style gives their row. Before
  compatibility mode 15, a percentage width includes the outer cell margins
  (#3024). All cells of a row share its largest top and bottom margins, so
  their texts start at the same height (#3029). A `w:start` margin is the left
  margin of the cell in right-to-left tables too (#3032).
- **Pictures and floating objects:** lines beside square-wrapped pictures and
  below floating tables, floating tables that must not overlap, and body text
  beside positioned tables in headers and footers are placed as in Word (#2687,
  #2688, #2690, #2761, #2780, #2857). Where a picture has text on both sides,
  the left part of a justified line stays in its own space; it could run under
  the picture (#3002). Before compatibility mode 15, positioned tables hang
  into the margin by one cell margin, and empty paragraphs beside them stand
  where Word puts them (#3020, #3021). A VML shape whose `w10:wrap` names no
  type no longer pushes the text aside (#3015). The size of a picture tile
  follows the resolution of the picture and no longer the `dpi` value of the
  fill, also in charts (#3022).
- **Inline pictures as wide as their line:** a picture that is wider than the
  rest of its line by less than a twentieth of a point stays on the line, as in
  Word. It used to move to the next line with everything after it (#3140).
- **Inline pictures beside square-wrapped drawings:** before compatibility mode
  15, a picture that is wider than the gap beside the drawing stays in the gap,
  as in Word. It used to move below the drawing. In every mode, a drawing that
  is anchored in front of such a picture no longer takes a line of its own
  (#3141).
- **Pictures at the page end on a document grid:** the last line of a page may
  reach into the bottom margin with half of the spare room of its grid cells
  also when it holds an inline picture or shape, and so may a paragraph that
  holds only anchored drawings. They used to move to the next page (#3143).
- **Height of lines with pictures on a document grid:** a line whose height
  comes from an inline picture takes whole cells of the grid, as in Word, also
  where the picture is raised or the line spacing is "at least". What follows
  such a line can move, and page breaks with it (#3165).
- **Lines with low pictures:** a line that holds only an inline picture lower
  than the text is at least as high as one line of text. Some of these lines
  used to be too low or too high, which moved what follows (#3161).
- **Lines of an exact height beside a drawing:** the text stands at the same
  height in the line as without the drawing. It used to be centred in the line,
  far too high in very tall lines (#3163).
- **Space below floating objects:** in compatibility modes 11 and 12 and in
  documents that state no mode, the space before a paragraph is kept below a
  floating object, as in modes 14 and 15 (#3068).
- **Drawings in headers:** text in a header stands beside or below a drawing
  with text wrapping as in Word, and the body starts below a drawing that
  leaves no room beside it. The place depends on the compatibility mode. Header
  or body text used to stand in the wrong place in such documents (#3134).
- **Outlines of pictures:** the line of a picture is drawn, around the picture
  as in Word. It used to be missing (#3148).
- **Shapes of pictures:** a picture that Word cut to a shape, such as an
  ellipse or a rounded rectangle, is cut to it, and its line follows that
  shape. The whole rectangle used to be drawn. Pictures with soft edges still
  have hard ones (#3159).
- **Old Word shapes (VML):** VML shapes, as older Word files hold them, are
  stacked with all other shapes and pictures of the page by their `z-index`.
  Many of them used to lie below every picture, so that labels over a picture
  were hidden (#3149). Shapes that are turned by a fraction of a degree are
  turned, curved arrows, braces, smileys and scrolls have their outline, and
  colours such as `#rgb`, `rgb(r,g,b)` and `buttonFace` are read (#3151).
  Shapes behind the text stand at their paragraph, where some used to stand too
  high on the page (#3149).
- **Arcs, shadows and WordArt in old Word shapes (VML):** arcs with their own
  end angle no longer disappear, and a shadow is drawn only where the shape
  turns it on, as in Word. In Node, WordArt has its outline (#3160).
- **Upright text in turned shapes:** text that stays upright in a shape turned
  by 90 or 270 degrees is laid out in the box that the turned shape covers on
  the page. It used to be set in the box before the turn, in a narrow column
  that could run off the page (#3152).
- **Footnotes:** footnotes in rows and lines below tall headers paginate
  without failing (#2651, #2652, #2723), and a `w:keepLines` paragraph with
  several footnotes in columns lays out (#2654). Columns above a continuous
  section are balanced by their own text on pages with footnotes, so they no
  longer come out uneven (#2968). A footnote paragraph that continues on the
  next page leaves at least two lines on each page unless its widow control is
  off (#3013). The rest of a footnote is printed before any section that starts
  on a new page, in all compatibility modes and column layouts, except in
  vertical text (#3029). A footnote that continues on the next page ends the
  text of its page, and a page break alone in its paragraph, or a new-page
  section after a continuous one, starts after the rest of the footnote.
  Several footnotes of one line or table row that do not fit on the page
  continue on the next pages instead of running past the page end. They are
  printed in the order of their references, and a later one waits until the one
  before it ends. Long footnotes with a page number field no longer keep a
  document from opening. Pages with long footnotes that hold pictures or
  equations no longer exceed the work limit, which kept some documents from
  opening (#3032). A footnote or endnote separator is used only when
  `settings.xml` lists it, as in Word; otherwise one single-spaced line of the
  Normal font holds the default separator (#3043). Footnotes that no page can
  hold together keep all their text: the table row is divided, the note
  continues on the next page, or a page is added. Such text used to be lost, or
  the document did not open (#3013, #3051). A note is not printed twice when
  its reference moves to the next page, and the notes of a repeated header row
  are printed once. A note that is set in several columns is balanced between
  them, so lines of the text can stay on a page that they used to leave
  (#3058). A page number in a footnote or endnote is that of the page with its
  reference (#3051).
- **Footnotes in table rows:** when the footnote of a table row does not fit on
  the page, the line with the reference and the start of the note stay there,
  and what stands below that line continues on the next page, as in Word. The
  whole row used to move. Before compatibility mode 15, the line also stays
  where only its note has no room; the note then starts on the next page. Rows
  that may not be divided and rows of an exact height stay whole. In
  compatibility mode 15, pages with several columns are laid out as before
  (#3059).
- **Footnotes beside positioned tables:** many documents that combine footnotes
  with positioned tables, several columns or rows taller than a page used to
  fail to open and now open. A row taller than a page is no longer printed
  twice. On pages with several columns, text keeps clear of a table positioned
  from the page or the margins in another column, so page counts can change
  (#3061).
- **Footnotes of positioned tables in columns:** on pages with several columns,
  the footnotes of positioned tables are printed once, and the rows leave room
  for them. The notes could be printed twice, text could be lost, and some of
  these documents did not open (#3162). Before compatibility mode 15, such a
  footnote, and that of a floating table placed at its paragraph, is not divided
  between pages where the page has room for it, as in Word. The lines of the row
  that do not fit above it continue on the next page (#3162, #3165).
- **Upright text in tables of footnotes:** upright text in a row that continues
  in the footnotes of the next page is laid out for the part of the row on each
  page. It used to be cut off at the edge of the cell (#3139).
- **Vertical sections:** upright tables no longer push the following text away,
  and footnotes and endnotes are placed around them (#2361, #2409, #2465,
  #2510, #2515). List labels are drawn like the text of their line: East Asian
  labels stand upright, other labels and symbol-font text are turned and
  centred, and a larger label widens its line (#2965, #2970). Embedded fonts
  use their vertical glyphs in Firefox (#2517). Punctuation in vertical text is
  compressed only where the line needs the room (#3024). Inline pictures are
  centred on their line, as in Word, also in table cells and text boxes with
  upright vertical text. They used to stand beside its middle (#3165, #3168).
- **Text boxes and ruby:** text boxes with `wrap="none"` are not wrapped at the
  box (#2599), and insets start inside an outline that is not painted (#2856).
  `rightVertical` ruby is set as a column to the right of the base, with Word's
  width (#2452, #2508, #2514, #2745). The total number of pages in a text box
  of a header or footer is shown; it used to be 1 (#3015). Rectangular text
  boxes with `wrap="none"` are as wide as their text. Text in other shapes uses
  the text rectangle of the shape, and a vertical flip of the shape turns its
  text (#3024).
- **Line height with ruby:** only the line that holds the ruby text is raised.
  All lines of the paragraph used to be as high as the tallest one (#3104).
- **Lowered drop caps:** the text beside a drop cap that is lowered or raised
  starts where it would without the drop cap. The lowering used to push the
  paragraph and everything after it down, so page breaks after such a drop cap
  can move (#3090).
- **Drop caps in the margin and at page ends:** a drop cap in the margin stands
  beside the text. In files saved by Word, which place it relative to the page,
  it used to be drawn off the page (#3108). In compatibility mode 15, a drop
  cap moves to the next column or page together with its paragraph and no
  longer stays behind alone (#3130). In sections with several columns, a drop
  cap anchored to the margin stands in its own column and no longer over the
  first one (#3119). Before compatibility mode 15, a paragraph whose lines are
  kept together and that is longer than its drop cap starts below it (#3118).
- **Right-to-left text:** the digits and symbols of `w:rtl` runs are ordered as
  in Word (#2866), a space at the end of a line stands where Word puts it
  (#2939), and `w:rtl` and `w:cs` runs take their size from `w:szCs` (#2860).
  Arabic, Syriac and N'Ko text with character spacing is painted at the
  positions it was laid out with (#1981, #2698).
- **Styles, lists and frames:** the style named Normal applies when no style is
  marked as default (#2567). List levels are found by their declared level
  (#2633, #2638), a level's frame applies (#2637) and a hidden list number is
  not drawn (#2647, #2648). A style that resets a frame removes it (#2618,
  #2626). The space of a paragraph border set to `none` is kept (#2655). A list
  level without indents no longer gets an invented one (#3015). Lists that
  refer to a numbering style (`w:numStyleLink`) show their numbers. Where both
  a style and its list level state indents, the indents of the style that
  selects the list, and of styles based on it, apply, but those of the styles
  it is based on do not (#3020). A style that switches numbering off keeps its
  own indents (#3021). A frame without a vertical anchor is placed from the top
  margin, and before compatibility mode 15 a frame without a vertical offset
  stands at its paragraph (#3024).
- **List numbers and custom tab stops:** the text after a list number that ends
  inside its hanging indent starts at a custom tab stop that lies before the
  indent. With `w:doNotUseIndentAsNumberingTabStop`, before compatibility mode
  15, it goes to the next custom stop also past the indent, or else to the next
  automatic stop before it (#3068).
- **Page numbers and headings in fields:** PAGEREF fields, as in tables of
  contents, show the page on which the library places the bookmark, and
  STYLEREF fields in headers and footers show the heading that applies to each
  page. Both used to show the text stored in the file. That text stays where
  the result cannot be computed, as for an unknown bookmark, for a bookmark in
  a paragraph that continues on the next page and for STYLEREF in the body, in
  locked fields (`w:fldLock`), and in Markdown and DOC files (#3082, #3169).
- **Restarted page numbers:** when a continuous section restarts the page
  numbers and begins with a page break, the restart counts from the page of the
  break. It used to come one page late, and an odd-page or even-page section
  after it could get an empty page (#3092).
- **Paragraph ids:** `paragraphId` is present again for documents saved by
  Word; it was missing since 0.75.0. Thanks to @jamestkelly (#2697, #2699).
- **Comments and search:** `goToComment` with a `pageIndex` waits for the
  layout while a document is still loading, also when the page is there but the
  comment is not yet; it used to return `false` (#2700). A comment in a
  paragraph with a page or column break, or after a page-break hint that Word
  saved, is placed at its own text; it used to have no place or a wrong one
  (#3000). Search finds letters inside a glyph that is partly cut off (#2360,
  #2700).
- **Progressive loading in a worker:** `load()` rejects instead of waiting
  forever when the fallback to the main thread fails. Thanks to @azarenkovg
  for the contribution (#2673).

### Fixed: Excel

- **Excel numbers:** General sections with literal text are shortened to the
  column, and numbers under the text format show as General (#2604), aligned to
  the left (#2742). The space that a number format reserves with `_`, as
  accounting formats do, is as wide as the character it names, also for text
  (#3012). `#` marks are centred in the cell and no longer disappear when the
  page is zoomed out (#2613, #2639, #2742). A number format such as `0.` or
  `0.##` keeps its decimal point where no decimals follow; in ODS files, a
  point before optional decimals is left out. Cells with the built-in
  accounting formats 41 and 43 are formatted also where the file does not
  contain the format code. In a column too narrow for one `#`, only a number in
  General format keeps a character; a number in another format is left out
  (#3028).
- **Excel built-in currency, accounting and fraction formats:** cells, linked
  chart axes and the data labels of bar and pie charts show the built-in
  formats 5 to 8, 12, 13 and 41 to 44 also where the file does not contain the
  format code. The currency formats then use `$`, whatever the regional format,
  which changes only the separators. Zero under a fraction format shows as 0
  instead of a blank cell (#3071).
- **Excel wrapped text:** a wrapped line no longer starts with the space at
  which the text was divided. Some texts need fewer lines, so rows without a
  stated height can be lower (#3074).
- **Excel cells:** indents take three spaces of the default font and also apply
  to right-aligned cells, "Shrink to fit" is corrected, percentile thresholds
  interpolate, and data bars take Excel's gradient (#2742). A merged cell keeps
  its icon when its first cell is scrolled out of view (#2604). Double borders
  are sharp, underlines and strikes are at least one device pixel wide, and
  superscripts and subscripts stand at the height Excel gives them (#3012). A
  row without a stated height is fitted to its content also where the sheet
  sets a default row height (#3028).
- **Excel conditional formats:** each icon set is drawn with its own shapes,
  such as flags, symbols, ratings and quarters; most sets used to be discs or
  triangles. Data bars and icon sets that hide the value of the cell do so,
  also in XLS and ODS files. A conditional format can remove a border of the
  cell (#3012). Icons take the size, place and colours of Excel, and a number
  beside an icon uses all the width that the icon leaves. Data bars run
  between the shortest and the longest length of their rule, which are 10% and
  90% where the file does not state them. A border that a rule sets or removes
  replaces the borders of both cells at that edge; in ODS files, a border that
  a rule sets is drawn only where it is the thicker one (#3028).
- **Excel character escapes:** `_xHHHH_` escapes such as `_x000D_`, which some
  programs write into cell texts, are read as the characters they stand for
  instead of being shown. This also applies to comments, names, number formats
  and the texts of charts (#2985, #2992).
- **Excel stacked text:** in a cell with stacked text and Wrap Text, a line
  feed starts a new column, from right to left. It used to take a place in the
  single column, so that the first and last characters were cut off. Automatic
  row heights follow the columns (#2984, #2993, #2998).
- **Excel files:** workbooks without a styles part open (#2931), and styles and
  shared strings are found under any part name (#2934).
- **Workbooks of Apache POI's streaming writer:** files written with
  `SXSSFWorkbook` of Apache POI 5.0.0 or later open, also those with the ZIP64
  mode `AlwaysWithCompatibility`. They used to be rejected as not being an
  Office Open XML document (#3073).
- **Excel objects in absolute anchors and text of shapes:** shapes, groups and
  pictures in an `xdr:absoluteAnchor` are drawn; only charts were. Text in
  shapes and text boxes follows the overflow settings of the file, which can cut
  it at whole lines or end it with an ellipsis. Hanging indents, right-to-left
  and justified lines, fields and empty paragraphs are laid out as in Excel
  (#3066). The charset of a font chooses the fallback font where the font is
  not installed (#3181).
- **Excel shapes and slicers:** text in flipped shapes is no longer mirrored
  (#2646), and symbol characters in a slicer header use the header's size and
  weight (#2522). Text stands in the text rectangle of a preset shape, also
  when the shape is flipped (#3027). Text that names no font takes the font of
  the workbook theme that its shape refers to, as in Excel. It used to be drawn
  in Calibri, whatever the theme (#3167).

### Fixed: PowerPoint

- **PowerPoint text:** a shape filled with a picture keeps its text, also in
  the MCP server's slide structure and search (#2619, #2624). Text in custom
  and preset shapes is laid out in the text rectangle of the shape, which
  follows a flipped shape (#2634, #2645, #3010). Lines in web fonts that are
  split into Unicode ranges take their position from the font, and the
  character spacing of one run no longer spreads to the text after it (#2945).
  Text shrunk by autofit takes whole point sizes and the reduced line spacing
  of PowerPoint. Titles and subtitles of title slides inherit their anchor and
  insets from the master, the insets of vertical text stay on the sides of the
  shape, and a tab in a hanging paragraph first stops at the left margin
  (#3010). Letter spacing follows each character, also between runs and at the
  end of centred and right-aligned lines (#3027).
- **PowerPoint lists and alignment:** list markers stand at their indent and
  never outside the text box, and centred and right-aligned lines keep their
  marker. Right-to-left paragraphs measure margins and indents from the right.
  Spaces at the end of a wrapped line no longer shift centred and right-aligned
  text, also in Excel shapes. The left margin is a tab stop beside the stops of
  the file, and insets larger than the shape no longer make the text disappear
  or move it out of place (#3022).
- **PowerPoint list numbers:** a bullet or a paragraph without a marker on a
  deeper level no longer makes the numbers of the levels above start again. A
  list starts again after a change of its number scheme or start value, and when
  its level comes back after a number of a higher level. Lists with letters
  continue after Z with AA, BB and so on, and circled, East Asian, Arabic,
  Hebrew, Thai and Hindi numbers are written in their own characters. All of
  these used to be plain digits. PPT files count in the same way (#3157).
- **PowerPoint text wider than its box:** in a right-aligned paragraph, a
  character that is wider than its text box, where the box wraps its text,
  starts at the left edge of the box and no longer outside it (#3062).
- **PowerPoint text columns:** each column is filled to the foot of the text
  box before the next one starts. The lines used to be divided evenly over the
  columns. If the text does not fit, the columns grow by as little as holds it
  (#3091).
- **PowerPoint lines with symbols:** a character of a symbol font, such as the
  arrow that PowerPoint writes for `-->`, counts for the height of its line
  with the size of that font. In a box that grows with its text, such a
  character used to move all lines up (#3095).
- **PowerPoint shapes and text boxes without height:** a shape with text whose
  height is 0 keeps that height, and its text stands around that line as in
  PowerPoint. Its outline used to be a tall box, and centred text stood too low
  (#3129). Text at the bottom of such a box used to stand up to about 16 pt too
  high, depending on the insets (#3120).
- **SmartArt text:** a line of SmartArt text has the natural height of its
  font, as in PowerPoint, and no longer 1.2 times the font size. Text of
  several lines used to drift upward (#3080). Where neither the font nor a
  substitute that a font source declares for it is available, lines keep 1.2
  times the size (#3131).
- **PowerPoint table fills:** the fills of neighbouring table cells meet
  without a gap. What lies behind the table used to show through as thin lines
  between the columns (#3122).
- **PowerPoint vertical table text:** in cells with East Asian or Mongolian
  vertical text, digits stand upright, two side by side, and are no longer
  turned (#3138).
- **PowerPoint placeholders:** a property that the layout placeholder of a slide
  placeholder does not state, such as the vertical anchor, bold or the
  alignment, comes from the master. It used to come from the first layout
  placeholder of the same type, so text could be bold or in the middle instead
  of at the top (#3075).
- **List levels in PowerPoint:** alignment, text direction, bold, italic,
  capitals and reflection of deeper list levels come from the style of that
  level. They used to come from the first level, and a text direction in a list
  style was not read. Text boxes and shapes take these properties from the
  default text style of the presentation too (#3105).
- **PowerPoint slide backgrounds:** a background picture in SVG is drawn sharp
  also when the file states a small size for it (#3073).
- **PowerPoint fills, pictures and links:** tiled picture fills repeat instead
  of being stretched. Strongly saturated theme colours, such as those of the
  Office 2007 theme, are corrected. A picture in a placeholder keeps the shape,
  outline and effects of the layout. Links take the link colour of the theme
  unless the file asks for the colour of the text (#3010).
- **Pictures that reach beyond their PowerPoint shape:** a stretched picture
  fill with negative insets is cut off at the shape. It used to be squeezed
  into it (#3124).
- **Outlines of PowerPoint pictures:** the line of a picture without a bevel is
  drawn wholly outside the picture. Half of it used to cover the picture.
  Pictures in ODP and PPT files follow the same rule (#3135).
- **PowerPoint double and triple connectors:** the slide shows between the
  lines of such a connector. The connector used to erase what lies under it
  (#3068).

### Fixed: lines, effects and pictures in several formats

- **Dashed lines in all formats:** the preset dashes of shapes, connectors,
  PowerPoint table borders and charts have the lengths that Office uses. Most
  of them were too long. Dashes with round or square caps no longer run
  together. Update image baselines that contain dashed lines (#3128).
- **Corners of lines in all formats:** the outlines of shapes and the lines of
  classic charts have round corners where neither the line nor its theme states
  a corner, as in Office. They used to be sharp. Newer chart types such as
  waterfall, funnel and treemap keep sharp corners, also as in Office. The
  outlines of old Word shapes (VML) are round too, except for rectangles, and
  shapes in ODS files take the corner that the file states. The tip of a very
  sharp corner is cut off a little earlier where the file states no limit
  (#3147).
- **Gradients in all formats:** gradients of two colours blend as in Office, on
  slides, in Word, Excel and charts, and also along a path. OpenDocument files
  keep an even blend, as in LibreOffice. On slides, a gradient line spans the
  width of its stroke, and arrowheads continue the gradient. A saturation
  offset (`a:satOff`) can go past full saturation, as in Office (#3010, #3027).
- **Shadows, glows and soft edges:** the effects have the size that PowerPoint
  gives them. Outer shadows of shapes and pictures spread up to three times too
  far, inner shadows lay on the opposite edge, glows had no solid part, and
  objects with a soft edge came out too large (#3065).
- **Inner shadows:** an inner shadow in a shape, picture or chart falls on the
  fill only. The outline is painted over the shadow and is no longer shaded,
  and an outline without a fill has no inner shadow, as in PowerPoint (#3132).
- **Combining characters:** in PowerPoint and Excel shapes, a combining mark or
  emoji sequence split over several runs is no longer broken apart (#2534,
  #2598).
- **Images:** equation previews in WMF keep `=`, `+` and Greek letters when
  the font has the default character set (#2622, #2627), EMF text takes the
  width that the file gives (#2524), and symbol text in EMF and WMF pictures is
  drawn in Node (#2708). WMF pictures with very complex clip regions stop at
  the decoded-image limit (#2876), and pictures with very many objects load
  faster (#2884).
- **WMF pictures:** pictures that Office converted from an EMF are drawn; many
  of them, such as pasted worksheets, equations and diagrams, stayed empty or
  lost their text. Block transfers that fill an area or copy a bitmap are drawn
  too (#3063).

- **EMF and WMF text in a symbol font that is missing:** its characters are
  taken from the font that Windows puts in its place, Symbol for a roman font
  and Wingdings for most others. They used to be boxes in EMF pictures, and
  always came from Symbol in WMF pictures (#3177).

### Fixed: equations

- **Equations in Word, PowerPoint and Excel:** tall brackets, braces, long bars
  and arrows are drawn without gaps or excess length. The parts of an equation
  can differ in size and colour; the whole equation used to have one size and
  the colour of its first coloured part. Skewed and linear fractions,
  separators, accents, limits, matrices and equation arrays follow the
  properties in the file and the spacing of the math font, and text inside an
  equation keeps its spaces and hyphens (#3008). Fractions and sums keep their
  full size in the cells of a display equation and are smaller in running text,
  where the limits of integrals stand beside the sign. Normal text in an
  equation can be bold or italic. The overline of an accent stands at the
  height of the math font's own; it was too high. Thin lines of small
  equations, such as fraction bars and overlines, no longer vanish on screens
  with a pixel ratio of 1 (#3030). The numerator and denominator of a fraction
  in a line of text stand as far apart as the math font says; they were too
  close together (#3044).
- **Sizes and spaces in equations:** a fraction bar is as wide as its widest
  part, and thin spaces stand beside fractions, sums, functions and tall
  brackets, as in Office. A fraction beside an operator takes less room than
  before. Rows of an equation array without alignment points are centred, and
  the letter spacing of equation text applies in PowerPoint and Excel. In Word,
  the fraction bars, roots and brackets of an equation share the size of its
  first text or part (#3067).
- **Commas in numbers of equations:** a comma between two digits belongs to the
  number and has no space after it, as in PowerPoint. This applies to all
  formats (#3146).
- **Word equations:** an equation alone in its paragraph is a centred display
  equation, also when the file does not mark it as one. Equations behind a
  centred, right or decimal tab, as in numbered equations, are drawn; they used
  to be missing. A line break in an equation starts a new line. Manual breaks
  of an equation take effect only where the equation does not fit in its line,
  and a display equation wider than its line starts at the left edge (#3030).
- **Indents of Word equations:** a display equation stands between the left and
  the right indent of its paragraph; the first-line or hanging indent no longer
  moves it (#3072).
- **Equations in PowerPoint and Excel shapes:** an equation is a display
  equation only when it stands alone on its line, also when the file does not
  mark it as one; beside text it stays in the line of the text. A display
  equation is no longer preceded or followed by an empty line, a tall equation
  no longer crosses the next line, and the line of an equation has the height
  that Office gives it (#3008, #3038, #3046). Fraction bars, roots and brackets
  share one size, the first that the equation states. Their colour is the one
  that the file gives them, or else that of the text before them in the
  equation (#3030, #3044, #3056).
- **PowerPoint equations:** rendering one slide with different `math` options
  no longer mixes their results (#2882). An equation breaks at its manual
  breaks (#3008). Display equations follow their own alignment and are centred
  without one, whatever the alignment of the paragraph (#3030); an equation
  beside a list marker is aligned like text (#3042). Several equations in one
  `m:oMathPara` start at the same place unless `m:jc` says otherwise, and the
  Markdown export puts them on separate lines. Table rows grow for their
  equations, which used to run into the next row (#3038). An equation no longer
  changes the height of the other lines of its text box (#3030). The letter
  spacing of a text before an equation stands between the two (#3042).
- **Excel equations:** an equation without a size has the default size, not
  that of the text before it (#3046).

### Fixed: charts

- **Value axes:** automatic ranges, steps and units follow Office, also for log
  axes, percent axes, one authored bound, low charts and deleted axes (#2694,
  #2757, #2801, #2806, #2840, #2849, #2862). Axes cross at the authored value
  or at the other axis' maximum (#2616, #2625, #2692, #2730), and series, lines
  and labels are cut or kept at the axis bounds (#2760, #2764, #2879). Labels
  that are wider than the chart no longer keep it from being drawn (#2635,
  #2642). A deleted value axis keeps the gridlines that the file states
  (#3028).
- **Category labels:** each label takes the number format of its own cell;
  those of a date axis share the format of the source (#2826, #2855). Dense
  labels are thinned out, turned or shortened as in Office, and several levels
  are drawn also for horizontal bars (#2748, #2839, #2854, #2893, #2897).
- **Legends:** legends at the top or bottom keep all their rows, and the keys
  of small legends no longer overlap (#2631, #2632, #2643). In a chart with a
  second pair of axes, areas come first, then columns, then lines (#2759).
  Trendlines are listed after all series, and a deleted legend entry removes
  the right one (#2996). The legend shows the marker symbol that the chart
  gives a series automatically (#3012).
- **Legends moved by hand:** a legend with a stored place no longer pushes the
  automatic plot area of a bar or column chart down. As in Office, the plot
  keeps its place, and a legend that was dragged onto it overlaps it (#3089).
- **Titles:** a title over a filled frame keeps its text colour, and frames
  stay clear of their text (#2691, #2711). The value axis title of horizontal
  bars is placed on the right axis (#2790). Titles of surface charts, 3-D
  charts and chart extensions stand where Office puts them, and long titles of
  chart extensions wrap. A title of a chart without a chart style shows its
  frame (#3012). A title whose text states no size or weight takes the defaults
  of its paragraph, and regular 18 pt without any (#3028).
- **Automatic titles:** a title that the file leaves without a text used to be
  blank in charts with several series and in chart extensions, and now shows
  "Chart Title". A chart without a title element shows the name of its only
  series if the file sets `c:autoTitleDeleted` to 0. A pie chart shows the name
  of its first series in both cases. The words "Chart Title" are always
  English, because the file does not record a language (#3018).
- **Places of titles:** a chart title or axis title that was moved by hand
  stands where Office puts it. It used to be 3 pt too far left and slightly too
  high. The lines of a wrapped title are centred without the space at the line
  break (#3114).
- **Data labels:** the order and separators of their parts, moved labels,
  percentage formats and scaling commas follow Office (#2758, #2765, #2837,
  #2890). Optional digits of a number format are no longer filled with zeros in
  charts: `#` shows nothing and `?` a space. As in Excel, the decimal point
  stays, so `0.##` shows 1 as "1." and not as "1.00". In OpenDocument files the
  point is left out too (#3012, #3018, #3028).
- **Pies, doughnuts and radar charts:** circles, rings, pie-of-pie and
  bar-of-pie plots and radar rings take Office's sizes, and radar charts with
  one or two categories are drawn (#2722, #2798, #2815, #2878).
- **Vertical category labels:** labels below or above the plot whose text
  direction is set to vertical are turned by 90 degrees. They used to stay
  horizontal. Stacked upright characters are drawn turned as well (#3179).
- **Charts with more than 10,000 points:** such a chart shows a note in its
  frame, and no longer keeps its page, sheet or slide from being drawn (#3094).
- **Bubble sizes:** the largest bubble of a chart follows the size of the chart
  without its title and legend, as in Office, and no longer that of the plot
  area. Most bubbles get larger, above all beside long axis labels (#3077).
- **Chart extensions (`@silurus/ooxml/chart-ex`):** the boxes of a box plot
  take Office's width, and boxes without categories share one category labelled
  1. Sunburst rings start with the largest part and have Office's size and
  hole, and treemap banners have room for their text. Waterfall and funnel
  points without a category are numbered (#3012). The category labels of a
  funnel keep their own font (#3008).
- **Waterfall labels:** data labels outside the bars of a waterfall chart stand
  closer to their bars, at the text inset that the file gives, as in Excel
  (#3078). A label without enough room beyond its bar stays inside the plot. It
  used to be drawn across the axis and over the category names (#3110).
- **Text boxes in charts:** italic text is drawn in italics, and lines wrap as
  in shapes (#3012).
- **Lines, ticks and error bars:** gradient and pattern lines on axes and
  gridlines, which were missing, are drawn in one colour, and ticks, error
  bars, up/down bars, the chart outline and data-table columns are corrected
  (#2693, #2712, #2713, #2714, #2716, #2717, #2718, #2721). Axis lines and
  gridlines without a stated colour are grey in charts of Office 2007 and in
  charts that name a chart style in the form of Office 2010 (`c14:style`).
  Automatic line markers use nine shapes in the order of Excel and grow with
  the line (#3028).
- **Markers and up/down bars:** in line charts with up/down bars, the markers
  of a series whose line is hidden are drawn above the bars. The bars used to
  cover them, also in stock charts of XLS files (#3086).
- **3-D charts (`threeD` option):** the box, its angle and depth, the walls,
  pies and the legend stand where Excel draws them. Line and area charts draw
  their series axis. Axis labels are placed and turned by the slope of their
  axis, long series names are shortened, and names that would overlap are left
  out. A picture on a wall or floor that is seen nearly edge-on, such as a
  stacked picture in a chart seen from almost above, no longer keeps the page,
  sheet or slide from being drawn (#3025).
- **Stacked areas:** where values are negative, each area starts at the sum of
  all areas before it, as in Office. Positive and negative values used to be
  stacked separately (#2996).

### Fixed: DOC, XLS and PPT (experimental)

- **DOC, XLS and PPT files that used to be rejected:** many more files open
  (#2263). The readers skip or approximate a structure they do not support in
  more cases, and accept more files written by other programs (#2538, #2547,
  #2553, #2558, #2560, #2561, #2568, #2571, #2573, #2574, #2584, #2585, #2628,
  #2715, #2740, #2751). Thanks to @azarenkovg (#2519, #2520, #2521) and @wadimk
  (#2628) for contributions.
- **Files saved by LibreOffice as DOC, XLS or PPT:** many of them used to be
  rejected and now open. Shape properties and drawings that the readers cannot
  map, and conditional formats, data validations and defined names whose
  formula cannot be read, are left out. Charts and equations stored as inline
  objects in DOC files show as pictures, and shapes without a type in PPT files
  keep their text (#3049, #3052).
- **DOC, XLS and PPT block arrows:** arrows keep the shape that the file gives
  them; some were drawn as the default arrow (#3052).
- **DOC:** run effects, floating tables in headers, contour wrapping around
  pictures and groups, inline drawing groups, text boxes without wrapping and
  paragraph frames without an anchor are drawn (#2549, #2575, #2577, #2578,
  #2580, #2581, #2588, #2565, #2628). Even pages use mirrored margins where the
  file asks for them. List paragraphs and numbered headings keep their own
  spacing, a style that selects a list keeps its indents, and note marks take
  the size and position that the file gives them (#3009). List paragraphs take
  nothing from the style that their list level is linked to, and text keeps
  clear of the outline of a shape (#3023). Text boxes and drawings are measured
  from the page, margin or text that the file names; some stood away from their
  shapes or off the page (#3049). The raised or lowered position of an inline
  picture applies, and a turned one takes the room of its turned outline and is
  no longer cut off (#3052).
- **DOC tracked deletions:** files with tracked deletions open. The default
  view leaves deleted content out and joins the paragraphs around a deleted
  mark; `showTrackedChanges` shows it (#2735, #2877, #2905).
- **DOC notes, lists and frames:** footnotes that are numbered anew on each
  page restart there, and the continuation notice of footnotes is printed. The
  text after a list number starts at the tab stop that Word takes. Frames
  without a vertical position stand at their paragraph, and line breaks that
  clear one side do so (#3068).
- **DOC tables:** paragraphs of one style keep their spacing in table cells
  when the file asks for it (#2948). Left-aligned tables start where Word puts
  them; many stood up to a cell margin beside that place (#3009). Centred and
  right-aligned tables in the text no longer stand too far left (#3036).
- **DOC and PPT fonts:** the family, pitch and character set that the file
  gives for a font, and in DOC also its PANOSE data and alternate name, select
  the fallback of a missing font, as in DOCX and PPTX files (#2946, #2954).
- **DOC and ODT fonts:** in main mode, served fonts keep their own line height,
  as they do for DOCX files (#2503).
- **XLS:** vertical shape text, text linked to a cell and the stored pictures
  of embedded objects are drawn. Workbooks with formulas that refer to several
  sheets, other workbooks or missing sheets open (#2530, #2531, #2541, #2542,
  #2552, #2555, #2582). In cells, the font colour of the cell wins over that of
  its table style; white header text used to be black (#3070).
- **XLS charts:** stock charts draw their lines and boxes (#2870), date axes
  are read (#2871), and bubbles are painted (#2928). Number formats, the date
  system, axis direction, category levels, gridlines, series colours, the
  second pair of axes and the stored places of the plot area, legend, title and
  data labels come from the file, except that labels moved by hand take the
  automatic place (#2737, #2752, #2842, #2865, #2868, #2883, #2891, #2899,
  #2900, #2911). Titles, labels and the legend show their frames, titles take
  the font of their text, text boxes are drawn, and an area without a fill
  stays empty (#3012). Horizontal 3-D bar charts take their perspective view
  from the file (#3025).
- **XLS charts, lines and bars:** the lines of the primary axes keep the
  colour, width, dash or absence that the file states, so nearly every chart of
  an XLS file changes. Gap width and overlap of bars, the angle of the first
  pie slice, the hole of a doughnut, and the place and rotation of axis titles
  come from the file. Inverted negative columns with an automatic line have a
  black outline (#3070).
- **PPT files:** background pictures, gradients and solid colours with their own
  rectangle, one-bit patterns, and connectors and freeforms written by
  LibreOffice are drawn (#2548, #2554, #2583, #2586, #2587, #2589, #2650,
  #3169). Text in shapes
  linked to the master takes its paragraph levels, subtitles are centred where
  the master says so, and links take the link colour of the colour scheme
  (#3010).
- **PPT files with parts that cannot be read:** a part that the reader cannot
  read, such as a shape, a fill or a picture, is left out, and the rest of the
  file is shown. The whole file used to be rejected; damaged files still are.
  More shape types, such as hearts, rings and action buttons, are drawn with
  their outline, also in DOC and XLS files (#3154). A picture frame that is
  filled with the default colour, white, no longer keeps a file from opening
  (#3142).
- **PPT shadows, shades and lines:** shadows of shapes are drawn also where the
  file has them only in its binary properties. A linear shade with two colours
  at one position blends on as in PowerPoint, double and triple connector lines
  are drawn as such, and text in newer preset shapes stands in the text
  rectangle of the shape. Compact shape paths, numbered paragraphs that state
  no numbering scheme, and links in every text shape are read (#3068).
- **Corners of lines in DOC, XLS and PPT files:** where a shape states no
  corner, the type of the shape decides, as in Office. Rectangles, triangles,
  text boxes, pictures and elbow connectors get sharp corners instead of round
  ones (#3137).
- **PPT freeform text:** text in a freeform that PowerPoint saved from a preset
  shape stands in the text rectangle of that preset. The `geometry` of such a
  shape names the preset and is no longer `custGeom` (#3099).

### Fixed: OpenDocument (experimental)

- **OpenDocument charts:** charts that mix columns, lines and areas draw every
  series (#2936, #2937). Pies and rings take LibreOffice's direction, hole size
  and pulled-out slices (#2921, #2930, #2935). Smooth lines set for the whole
  chart are curves, and stepped lines are drawn straight (#2810, #2817). Data
  labels wrap at LibreOffice's width (#2898). Error bars and category labels of
  several levels are drawn, trend lines have their own line, equation and
  length, and the stored places of the plot area and the axis labels are used.
  Default fills, outlines and title weight are those of LibreOffice, and
  literal series names appear in the legend (#3011).
- **OpenDocument chart lines and labels:** grid lines keep the dash, colour and
  width that the file states, also those of minor grids and of the second value
  axis, and that axis keeps its own line and minor tick marks. An axis whose
  style names no colour is black, as in LibreOffice, and no longer light grey.
  Data labels show their legend key where the file asks for it, and in charts
  of bars only, a bar that is cut off by the end of the axis keeps its label
  (#3087).
- **OpenDocument chart parts:** scatter and bubble series on the secondary
  value axis, 3-D line charts, the range lines and bars of stock charts and the
  lines between stacked bars are drawn. The legend of a bubble chart with one
  series names the series (#3111).
- **OpenDocument shapes and second axes:** in ODT files, shapes that
  LibreOffice wrote for a Word file have their full size, and their text stands
  in the text area of the shape. In ODS files, ellipses and arcs from Excel are
  drawn. In charts of ODP and ODS files, horizontal bars on two value axes have
  a scale for each, and a line over columns has its own category axis (#3106).
- **OpenDocument groups, mirrored shapes and holes:** in ODT files, a group
  that stands in the line like a character is one object, and the lighter and
  darker shades of a shape are drawn. Mirrored shapes that are turned have the
  direction of LibreOffice, and arcs of some shapes run the right way round. In
  ODT and ODS files, an outline inside another one is a hole (#3123).
- **ODT line grids and borders:** on pages with a line grid, lines, empty
  paragraphs and tables take as many grid lines as in LibreOffice, and text
  boxes and notes do not follow the grid. Page counts can change. Neighbouring
  paragraphs with equal borders share one box, without a line between them
  (#3153). Text frames that may break between pages do not follow the grid
  either (#3165).
- **ODT dashed lines:** the lines of shapes have the dashes that the document
  defines. Only two patterns used to be drawn, so long dots stood too close
  together (#3155).
- **ODT:** whether adjoining paragraph margins add up or the larger one
  applies, and whether the last margin in a cell, header or footer counts,
  follows the settings of the file. The gutter is no longer added to the page
  margin, which already contains it, a page break before a first table leaves
  no empty page, and embedded bold and italic fonts are used (#3011). In text
  with Hebrew or Arabic, commas, full stops, brackets and digits stand on the
  correct side of their words, and all characters of right-to-left text take
  the complex font, size and weight, as in LibreOffice. Fields, note numbers
  and list labels follow the same rules (#3045).
- **ODT text frames that break between pages:** frames in the body text that
  may break, such as the floating tables that LibreOffice writes for a DOCX or
  DOC file, continue on the next page. Their lower part used to be lost. Such a
  file can have one page more than in LibreOffice (#3054).
- **ODT table rows that keep together:** a row that may not break but is longer
  than a page is cut between its lines, as in LibreOffice. Its last lines used
  to be lost (#3101).
- **ODS cells:** text runs over the empty cells beside it unless the style of
  the cell asks for wrapping. LibreOffice writes wrapping into the default cell
  style of every file and does not apply it. Fills, borders and alignments of
  that default style no longer apply either. Times and dates whose format has a
  text section, such as `h:mm;@`, show in that format (#3087). Short Japanese
  eras in cell dates show their letter, such as M32 (#3111).
- **ODP and ODS:** objects that are hidden, or visible on the printer only, are
  left out. Table rows on slides are as high as their content and fill the
  frame of the table. Straight lines stored as paths keep their length.
  Conditional formats whose style has a display name apply, and the members of
  a group on a sheet are stacked in their order (#3011).
- **Automatic text colour in ODP and ODS shapes:** the text is white on a dark
  background and black on a light one, as in LibreOffice, also over gradients,
  hatches and transparent fills, and in the table cells of ODP files. In ODS
  shapes it used to be always black (#3145).
- **ODP hatch fills:** the lines of a hatch are thin, as in LibreOffice; dense
  hatches used to look much too dark (#3133). In Node, a slide with a hatch
  fill renders; it used to fail with an image dimension error (#3073).

### Fixed: bundlers, viewers and Node

- **Equations in webpack and Next.js:** `@silurus/ooxml/math` loads in
  applications built with webpack 5 or Next.js; it used to fail there. A Next.js
  server route that is built with webpack needs
  `serverExternalPackages: ['@silurus/ooxml']` for it. In Node, `getImage()` and
  `getMedia()` of a PPTX session reject with an `Error` when the part is
  missing, and no longer with a string (#3064).
- **Memory of `PptxScrollViewer`:** a closed viewer releases its slides and
  their canvases. The loading animation used to keep them in memory (#3073).
- **Comments beside the page:** in `DocxScrollViewer` and `PptxScrollViewer`,
  comment cards on the right were cut off when page and cards fit in the viewport
  only together. The page now moves left by the width that is missing, and it
  can do so once when the comments arrive late. Thanks to @azarenkovg (#3175).
- **Letter spacing in Node:** slides rendered with skia-canvas measure text
  with letter spacing as a browser does. The text used to be laid out too wide,
  so centred, right-aligned and justified text moved and lines could break
  early (#3112).
- **Safari and Firefox:** in Safari and other WebKit browsers, shadows, glows
  and soft edges are blurred; they were painted sharp. A reflection stays sharp
  there. Strikes in Word documents were a thick bar down to the baseline in
  WebKit and are thin lines now. In Firefox, empty paragraphs on a document
  grid keep their height with web fonts that are loaded in parts, so page
  counts can change. Text of EMF pictures whose font is missing is drawn in the
  serif, sans-serif or monospaced class of that font, and no longer in the
  default font of the browser (#3079).

### Dependencies

- `serde_json` is updated past RUSTSEC-2026-0649 and RUSTSEC-2026-0650 (#2518).

## 0.91.2 — 2026-12-06

Compatible patch release. No migration is required.

- **Excel and VS Code: shortcuts on non-Latin keyboards:** Ctrl+C in
  `XlsxViewer` and Ctrl+F in the VS Code find popup did nothing on keyboard
  layouts whose keys do not produce Latin letters. They now work on any
  layout. Shift, Alt/AltGr and IME composition keep their previous behaviour
  (#2473).
- **Excel: copy without the async Clipboard API:** copying a selection failed
  where the async Clipboard API is unavailable, such as a page served over
  plain HTTP. It now falls back to the browser's copy command (#2472).
- **Word: deleted note shapes in markup view:** with `showTrackedChanges`, a
  shape in a deleted footnote with a margin-relative vertical alignment was
  painted over the notes at the page margin. It now sits above the page's
  notes, where a live note shape sits (#2407).
- **Word: long note continuations before a new-page section:** a section that
  starts a new page used to begin above the tail of a long footnote continued
  from the previous section. The note tail now ends on its own pages first,
  as Word does (#2456).
- **Word: objects laid out in a table cell:** a floating object with
  `layoutInCell` aligned to the bottom or right now aligns within its cell
  rather than the page, so the table no longer splits across pages. Floating
  objects in an exact-height row are no longer cut off at the cell edge
  (#2458).
- **Word: long tables with drawings in cells:** a long table whose cells hold
  drawings positioned relative to the cell, such as a form with arrow
  connectors, loaded in time that grew with the square of its length. It now
  loads in near-linear time (#2466).
- **Word: page breaks inside a text frame:** a page break before a later
  paragraph of a shared text frame was ignored, so the whole frame stayed on
  one page. The frame now splits at that paragraph, as Word does (#2398).
- **Word: body under a tall header or footer:** a body table under a header
  or footer that covers the whole body area failed to render. It now lays out
  one row per page, in linear time (#2443, #2485). In documents saved before
  Word 2013 compatibility mode, a header or footer taller than the page now
  shows up to half the page and the body flows directly below it, where it
  used to be placed one item per page at the page bottom (#2483). A table row
  that no longer fits in a band narrowed by the header and footer is placed
  whole at the page start instead of being clipped across blank pages
  (#2491).
- **Word: explicit baseline alignment:** text with `w:vertAlign` set to
  `baseline` stayed small and raised when its style made it superscript or
  subscript. It now renders at full size on the baseline (#2489).

## 0.91.1 — 2026-12-03

Compatible patch release. No migration is required.

- **Excel: conditional format solid fill:** a conditional format whose solid
  fill carried a black foreground colour beside its background colour painted
  the cells black. It now paints the background colour, as Excel does (#2469).

## 0.91.0 — 2026-12-02

Minor release. It adds the `regionalFormat` option, element enumeration for
Word pages and PowerPoint slides, Word page backgrounds, footnotes beneath the
text and per-page footnote numbering, run-language text shaping in Word, and
on-demand loading of the classic chart renderer, together with many layout
fixes for Word, PowerPoint, Excel and charts. It also contains the fixes of
0.90.1 and 0.90.2. Two changes may need action. The deprecated `useGoogleFonts`
option is removed from the types; a value still passed at run time is ignored
with a warning and never throws, so replace `useGoogleFonts: true` with
`fonts: [googleFonts()]`. In a browser whose language is not English,
spreadsheet numbers and dates now follow that language by default; pass
`regionalFormat: 'en-US'` to keep the en-US forms.

### Added

- **Regional formats:** the `regionalFormat` load option takes `'auto'` (the
  default, from the browser language) or a BCP 47 tag. It selects the decimal
  and group separators, built-in formats 14 and 22, the system date and time
  formats `[$-F800]` and `[$-F400]`, and month and day names for spreadsheet
  cells, CSV and TSV previews, and charts in XLSX, PPTX and DOCX, in main and
  worker mode and in Node sessions. In an en-US browser the output is
  unchanged (#2346, #2349, #2350, #2391, #2396, #2422).
- **Element enumeration:** `DocxDocument.collectPageElements(pageIndex, options?)`
  and `PptxPresentation.collectSlideElements(slideIndex, options?)` list every
  rendered element of a page or slide in paint order, including overlapping
  and covered occurrences. Each item is the context that `getElementContextAt`
  reports for that occurrence, with `point` at the centre of its bounds. Main
  and worker mode return the same results. Thanks to @lukethacoder for the
  contribution this builds on (#2285, #2464).
- **Word page backgrounds:** `w:background` renders when the document turns
  on background display: solid and theme colours, VML gradient, picture, tile
  and pattern fills, and DrawingML background drawings (#2305).
- **Word footnotes:** footnote numbering that restarts on each page, Word's
  note number formats and default separator geometry, footnotes placed
  beneath the text, and the footnote continuation notice story (#2330,
  #2335, #2401, #2439).
- **Word run language:** text is shaped in the language of its run
  (`w:lang`), so OpenType language forms (`locl`) appear where the font has
  them. Omitted `w:lang` attributes inherit per axis, and cursive joining is
  kept across run-language seams. ODT documents follow the same rule
  (#2121, #2400, #2402).
- **Internal resource ceilings:** `resourceLimits.internalLimitScale` raises
  the internal work, byte and count ceilings by a factor from 1 to 1024
  (#2341, #2410).
- **Legacy readers (experimental):** the DOC, XLS and PPT readers render many
  structures that used to reject the whole file, and DOC sources support
  `toMarkdown()` (#2265–#2268, #2271–#2273).
- **Site:** `/llms.txt`, `/llms-full.txt` and Markdown versions of the API
  reference (#2342).

### Changed

- **Chart renderer loaded on demand:** the classic chart renderer is a
  separate chunk of each format that loads when a document shows a chart.
  Documents with charts render as before (#2426).
- **Published chunks:** the published ES chunks no longer contain whitespace
  (#2425).
- **`useGoogleFonts` removed from the types:** see the note above (#2428).

### Fixed: Word

- **Clipping:** table-cell and fixed text-box content is clipped to the cell
  or box. `DocxTextRunInfo` reports the clip as `clips`; overlays drawn from
  `onTextRun` or `collectPageRuns()` should apply it (#2334).
- **Tables:** AutoFit columns resolve from content and preferred widths, cell
  spacing is added outside the cells, interior merged-cell borders are
  charged, multi-column cells lay out as one full-width column, a spanning
  cell's one-line content is shared by column maxima, a row grows to the page
  band for a `layoutInCell` object taller than the page, side borders stay
  under a page-end row clip, upright tables of one-column vertical sections
  paginate and keep `keepNext`, and a table-admission crash is fixed (#2321,
  #2336, #2340, #2371, #2423, #2429, #2438, #2446, #2450).
- **Vertical text and ruby:** line boxes are centred, ruby guides are
  upright and `w:rubyAlign` is honoured, `tbLrV` and `tbRlV` sections map
  their margins and frames, underlines go on the over side, text boxes with
  `eaVert` use the vertical glyph plan, and upright anchors resolve on
  physical frames (#2314, #2316, #2318, #2322, #2327, #2337, #2451).
- **Footnotes and keep-with-next:** the waiting footnote queue is worked from
  its front, band recovery and multi-column replay are fixed, table-footnote
  admission converges, and keep-with-next keeps the successor's first
  fragment (#2309, #2383, #2386, #2414, #2440).
- **Headers, footers and frames:** page- and margin-anchored header and
  footer frames are placed on the page, headers and footers taller than the
  body area lay out, only the lines within the displayed extent of a tall
  header or footer are shown, a page or column break inside a header or
  footnote ends the line, neutral default frames stay in paragraph flow
  (including a bare zero-size default frame), and a vanished paragraph mark
  keeps shared frame wrapping (#2320, #2344, #2397, #2435, #2442, #2444,
  #2459, #2460, #2462).
- **Paragraphs and text:** a new paragraph border box starts where the
  indents change, a paragraph border reserves its full stroke width and
  space, double and compound rails fill the reserved band, pattern shading is
  painted over an automatic fill, `w:ind` character-unit indents resolve, a
  numbering level with the nothing or space suffix starts the body after the
  marker, `w:fitText` regions are compressed by horizontal glyph scaling, and
  punctuation cells are kept under `characterSpacingControl` in mode 15
  (#2338, #2419, #2432, #2433, #2455, #2457, #2461, #2463).
- **Pagination and spacing:** space before is dropped at a column top reached
  by overflow, empty continuous-section marks collapse, an off-grid empty
  mark is admitted at the page edge only when its line fits, a hidden
  anchor-only paragraph joins the next paragraph, a column break keeps its
  paragraph mark, body fit is decided at half-EMU resolution, and HTML
  automatic spacing resolves as in Word (#2308, #2313, #2324, #2328, #2421,
  #2431, #2437, #2441, #2447).
- **Drawings and sections:** inline objects move with their run position,
  rotated inline drawings are sized by their turned footprint, anchored
  drawings align by their effect-widened box, and anchored drawings and VML
  shapes in text boxes and notes are laid out (#2311, #2315, #2319, #2329).
- **Windows hosts and other:** lines are measured from proportional advances
  on hosts that grid-fit fonts at small sizes, Noto Sans JP line metrics and
  exact-line baselines are corrected, book-fold and two-on-one sections lay
  out on the authored page, page-anchor line deferral cycles settle, and
  three Japanese documents that failed layout open (#2302, #2306, #2307,
  #2310, #2333, #2339).

### Fixed: PowerPoint, Excel and charts

- **PowerPoint:** table rows grow to fit wrapped text; tab stops and the
  default tab size resolve through the list-style chain; a tab at the start
  of a line stays alone when nothing fits after its stop; gradient-filled
  text runs paint their gradient; and fast slide navigation no longer shows
  a stale render or media frame (#2351, #2385, #2387, #2390, #2392).
- **Excel:** cells that share a formula report their own shifted formula,
  lines and connectors are hit-tested against the stroke, and a stand-alone
  shape whose stored transform is all zeros is drawn (#2379, #2424, #2430).
- **Charts and graphics:** a line group on a visible secondary category axis
  renders, funnel and region-map ChartEx charts are selected in XLSX and
  DOCX, date axes with sub-day intervals label each day once, trendline
  labels keep their R² line, `lin scaled=1` gradients use the inverse
  transpose of the frame scale, and PackBits-compressed TIFF strips decode
  (#2312, #2380, #2381, #2389, #2418).
- **Packages:** an OOXML package with bytes after the end-of-central-directory
  record opens (#2378).

## 0.90.2 — 2026-11-20

Compatible patch release. No migration is required. Two Excel viewer fixes,
a fix for legacy Word (`.doc`) documents with an unnamed font, and a
dependency update for a security advisory. They are described below.

- **Excel: search after it was cleared or replaced:** activating a search
  match could still change the sheet or scroll the view after the search
  had been cleared, replaced by a new search, superseded by another match,
  or overtaken by manual sheet navigation. A cancelled activation now
  resolves to `null` and leaves the displayed sheet and viewport alone, and
  the sheet that stays displayed is no longer released from the cache.
  Thanks to @lukethacoder for the contribution (#2279).
- **Excel: shape outlines and arrow heads at sheet zoom:** shape and
  connector outline widths, dash patterns and line ends (arrow heads) now
  scale with the sheet zoom together with the shape geometry. Previously
  they kept their 100% size, so outlines and arrow heads looked thin when
  zoomed in and heavy when zoomed out. Rendering at 100% is unchanged
  (#2251, #2297).
- **Legacy Word: unnamed font in the font table:** a `.doc` file whose font
  table contains an entry with an empty name (for example a document
  generated by a script and then saved by Word) was rejected as
  unsupported. The entry is now accepted: it takes its alternate name when
  the entry declares one, and otherwise text that selects it is drawn with
  the run's other font or the default font. Thanks to @samli-jolli for the
  contribution (#2292).
- **Dependency security update:** the Rust `zip` crate is updated to 9.0.5
  for RUSTSEC-2026-0548. The advisory concerns `ZipStreamReader`, which this
  library does not use.

## 0.90.1 — 2026-11-17

Compatible patch release. No migration is required. Two Word layout fixes, a
fix for relative WASM URLs on pages with a `<base href>`, and two VS Code
extension fixes: the parser WASM loads, and an editor tab that was
hidden and shown again renders. They are described below.

- **Word: tables without rows:** a table with no rows (`w:tbl` without
  `w:tr`, as template engines produce when a repeated row is bound to an
  empty list) no longer fails layout with "Document page budget exceeded".
  It takes no space, in flow, floating or next to another such table. Thanks
  to @mskalnik for the contribution (#2269).
- **Word: page and column breaks in headers, footers and notes:** a header,
  footer, footnote or endnote that contains a page or column break
  (`<w:br w:type="page"/>` or `"column"`), a paragraph-level `w:sectPr` or a
  Cover Pages building block no longer fails layout with "Unsupported …
  story block". These stories cannot start a page or column, so the break is
  ignored and the paragraph is kept whole, as in table cells and text boxes;
  a section break or Cover Pages block there starts nothing. The main body
  is unchanged (#2274).
- **Relative `wasmUrl` with `<base href>`:** a relative `wasmUrl`, and the
  relative URL of the bundled parser WASM, are now resolved against
  `document.baseURI` instead of the page location, so a page with a
  `<base href>` loads the parser from the directory it names. Absolute URLs
  behave as before (#2212, #2270).
- **VS Code extension: parser WASM failed to load:** opening a DOCX, XLSX or
  PPTX file could fail with HTTP 403 or 408 for the parser WASM, in local
  windows and over Remote SSH. VS Code's webview service worker does not
  answer resource requests issued from a Worker, and the parser worker
  fetched the WASM itself. The webview document now fetches the WASM and
  passes it to the worker as a Blob URL (#2212, #2270, #2278).
- **VS Code extension: editor tab shown again:** an editor tab that was
  hidden, for example by switching to another tab, and then shown again
  stayed on the loading spinner. VS Code re-creates the webview document of a
  hidden custom editor; the re-created document is now initialized again
  (#2278).

## 0.90.0 — 2026-11-16

Minor release that lets applications choose where web fonts come from and
adds experimental OpenDocument reading through a new optional package. Two
changes may need action. If you pass `useGoogleFonts`, replace
`useGoogleFonts: true` with `fonts: [googleFonts()]`. The alias still works in
0.90 with a warning (when `fonts` is also given, `fonts` wins); from 0.91.0 it
is ignored with the same warning, and never throws. If your page has a Content Security Policy and loads web fonts, allow
the font file host (for example `fonts.gstatic.com`) in `connect-src` as well
as `font-src`: font files are now fetched, and a blocked fetch falls back to
the host fonts (see **Served font line heights** below). See the
[0.89 to 0.90 migration guide](docs/migration-0.90.md). It also
contains the fixes of 0.89.10, 0.89.11 and 0.89.12.

- **Font sources:** the new `fonts` load option takes an ordered list of
  sources, built with `googleFonts({ baseUrl?, substitutions?, additionalFamilies? })`,
  `fontCssApi()`, `fontCss()`, `fontFiles()` (URLs, `data:` URLs or bytes)
  and `fontResolver()` for authenticated or private services. Every source
  takes `substitutions`; `fontCssApi()`, `fontCss()` and `fontFiles()` also take
  `credentials`. `googleFonts({ additionalFamilies })` adds Google families
  outside the preset's catalog. A resolver (type `FontResolver`) receives the
  missing family names as `demand.authoredFamilies` and
  `demand.fallbackFamilies`; in what it returns, unknown properties are
  ignored and `weight` may be a number. A `FontSource` is opaque, and `fonts` accepts only values
  the factories returned. The factories are exported from `@silurus/ooxml`
  and from each format entry, along with `officeFontSubstitutions` and
  `googleFontsSubstitutions`. DOCX, XLSX and PPTX behave the same in main and
  worker mode: in worker mode the page runs a resolver and also fetches the
  URLs it returns, so cookies and authentication behave as in main mode.
  Faces from a source belong to the document that loaded them: two documents
  open at once never paint with each other's faces. Nothing is requested
  without a source (#1460, #1497).
- **Custom Google Fonts origin:** `googleFonts({ baseUrl })` sends the
  stylesheet requests to a regional mirror or an internal proxy instead of
  `fonts.googleapis.com`. In 0.90 `baseUrl` must be an origin (no path). Redirects are followed and the font file URLs in the
  returned CSS are used as given, so the mirror controls where those go. A
  failing origin keeps the host fonts and is never replaced by another source
  (#1497).
- **Fewer font downloads:** DOCX and XLSX now load only the `unicode-range`
  subsets that the document's text paints, as PPTX already did.
- **Font loading cost:** with font sources, first display does less work.
  The subsets a document needs are now worked out precisely for accented,
  Vietnamese and Indic text, right-to-left text, ruby, vertical text,
  pictures, charts, numbered lists, equations and WMF/EMF text (read from
  the picture just before it plays), where the whole family used to be
  downloaded. Each face is built as its download lands, `googleFonts()` faces
  are registered from their URL so the browser decodes them off the main
  thread, Google Fonts files download 32 at a time, a served face's line
  metrics are measured once per family, and the font-source code loads only
  when `fonts` is configured and while the worker parses. Rendering is
  unchanged (#2210, #2217, #2220, #2224, #2226, #2231–#2234, #2236–#2238,
  #2250, #2253, #2260).
  Measured against 0.89.11 with `fonts: [googleFonts()]` in Chromium (median
  first paint of Japanese test documents and decks): with an empty cache the
  first page appears 19–44% sooner, and in worker mode up to 51% sooner. With
  a warm cache on the main thread it appears 13–42% later (for example
  487 → 651 ms), because 0.90 downloads each face file itself to read its
  metrics and registers it again on every load, where 0.89 left a warm load
  to the browser's font cache. Latin documents differ by tens of
  milliseconds at most. See the
  [migration guide](docs/migration-0.90.md#first-display-time).
- **Excel: connectors and arrow heads:** connector shapes (`xdr:cxnSp`) and
  the line ends of connectors, line shapes, callout leaders and
  custom-geometry lines are drawn, as in 0.89.12. The line-end code is now
  shared with PowerPoint, whose drawing is unchanged (#2240, #2243).
- **XLSX repaint:** scrolling and repainting a sheet no longer rebuild its
  render index (cell map, merges, conditional formats, table styles) on every
  frame, which took most of each frame on large sheets (#2230).
- **Served font line heights:** DOCX lays out a face from the `fonts` option
  with Word's line rule from the face's own OpenType tables (including the
  line gap and, for variable fonts, the MVAR usWin deltas), as for an
  installed or embedded face. Before, such a face got the canvas font box,
  which leaves out the line gap, so its lines were too tight. To read the
  tables, the library now fetches the font files of `googleFonts()`,
  `fontCssApi()`, `fontCss()`, `fontFiles()` and, in main mode too,
  `fontResolver()` itself with `fetch()` (one request per needed
  `unicode-range` subset, for every source and both `credentials` settings;
  the same requests in main and worker mode) and registers each face from those bytes. **CSP:** the font file
  host (for example `fonts.gstatic.com`) now needs `connect-src` as well as
  `font-src`.
- **Resource safety:** font sources have fixed limits. A factory input beyond
  one throws the new `OoxmlError` code `font-source-limit`; a limit reached
  while a document loads fails only the families concerned, with a warning,
  like a network failure. The limit values, and the `quota` and `metric`
  strings of `error.violation`, may grow in later minor releases.
- **OpenDocument (experimental):** the new optional companion package
  `@silurus/ooxml-opendocument` reads OpenDocument files into the existing
  models, so the ordinary viewers, loaders and Node sessions display them
  without an intermediate OOXML package (#1934). Each format is a separate
  opt-in entry: pass `odp` (`@silurus/ooxml-opendocument/odp`, `.odp`/`.otp`)
  to the PPTX viewers and loaders, `odt` (`/odt`, `.odt`/`.ott`) to the DOCX
  ones and `ods` (`/ods`, `.ods`/`.ots`) to the XLSX ones, for example
  `new PptxViewer(canvas, { odp })`. A reader claims a package only by its
  `mimetype` file; other input keeps the OOXML path. Importing a reader
  fetches nothing: its source module and WASM load only when a matching file
  is opened, and `createOdp()`, `createOdt()` and `createOds()` take
  `{ moduleUrl, wasmUrl }` for relocated assets. The readers render every
  feature they read, as ODF 1.3 specifies, with LibreOffice as the reference
  where it leaves a choice, and draw what the target model cannot express
  exactly with its nearest equivalent. They reject only corrupt, encrypted
  (`unsupported-encryption`) or unsafe packages, and packages over a resource
  limit; they never run scripts, macros or forms or fetch external resources.
  Install the package at exactly the same version as `@silurus/ooxml`; a
  mismatched pair fails with `companion-runtime-mismatch`. Without the package
  nothing changes. See [docs/opendocument.md](docs/opendocument.md) and the
  [OpenDocument guide](https://ooxml.silurus.dev/opendocument/) (#2168, #2169,
  #2170, #2189, #2205, #2208, #2245, #2246, #2247, #2255, #2257).
- **Failed package parts:** a new `partFailures` getter on `DocxDocument`,
  `PptxPresentation`, `XlsxWorkbook` and every viewer lists the parts that
  failed to parse, and the new `onPartFailure` viewer option is called once for
  each. These are the parts whose "could not be displayed" placeholder is
  painted, plus an XLSX shared part such as `xl/sharedStrings.xml`. They never
  reach `onError`, and `load()` still resolves. XLSX sheets are reported when
  their model is first loaded (#1974).
- **Placeholder text:** the new `errorPlaceholder` option, on viewers and on
  the engines' render options, replaces the placeholder's title and detail
  text. It is a `{ title?, detail? }` object (`detail: null` hides the detail
  line) or a function of the failure. The function runs on the main thread,
  including in worker mode. Without the option the placeholder is unchanged.
  This is additive, so no migration is needed (#1974). The code that lays out
  and paints a placeholder is fetched with the first failed part, so a file
  without one does not load it (#2248, #2259).
- **Node picture bytes:** `DocxDocumentSession` and `XlsxWorkbookSession`
  (from `openDocxDocument` and `openXlsxWorkbook` in `@silurus/ooxml/node`)
  now have `getImage(path, mimeType?)`, as `PptxPresentationSession` already
  had. It returns the bytes of a picture as a `Blob`: for a `.docx`/`.xlsx`,
  a picture part (a part whose content type is `image/*`, such as the paths
  the model names), and for the `legacyDoc`, `legacyXls`, `odt` and `ods`
  sources a picture path their model names (such as `legacy-doc/image/0`).
  Any other path rejects that call only. Reads count against the session's
  resource limits, a resource-limit failure fails the session, and the call
  rejects after `close()`. This is additive, so no migration is needed
  (#2180).
- **Fixed:** a DOCX whose `word/document.xml` cannot be parsed now opens with
  the "This document could not be displayed" page. Before, `load()` rejected
  with a `RangeError` because the placeholder page had a 0×0 size. The page
  now uses the ECMA-376 default page size, US Letter (#1974).
- **Hidden slides in the scroll viewer:** `PptxScrollViewer` takes the
  `hiddenSlideMode: 'show' | 'skip' | 'dim'` and `hiddenSlideDim` options of
  `PptxViewer`, plus `setHiddenSlideMode()`, `hiddenSlideMode` and
  `visibleSlideCount`. `'skip'` leaves hidden slides out of the scroll:
  `scrollToSlide()` and internal hyperlinks aimed at a hidden slide land on the
  next shown slide (else the previous one), `findText()` does not match hidden
  slides, and `goToComment()` on one resolves `false`. Reported indices
  (`onVisibleSlideChange`, `topVisibleSlide`, find locations) stay absolute
  deck indices, as in `PptxViewer`. `'dim'` draws hidden slides under the same
  overlay as `PptxViewer`. The default `'show'` is unchanged (#2181).
- **Every slide hidden:** with `hiddenSlideMode: 'skip'` and every slide
  hidden, both `PptxViewer` and `PptxScrollViewer` now behave fully as in
  `'show'`. This changes 0.89.9, where `PptxViewer` drew the requested slide
  but `findText()` returned no matches; it now matches every slide (#2181).
- **Previous-slide links in `'skip'` mode:** in `PptxViewer` and
  `PptxScrollViewer`, a "previous slide" action link whose previous slide is
  hidden now goes to the shown slide before it, as `prevSlide()` does. It used
  to land on the next shown slide, which is usually the slide it started from.
- **Deprecated:** `useGoogleFonts` is an alias of `fonts: [googleFonts()]` and
  warns once per JavaScript realm. When `fonts` is also given, `fonts` wins:
  the alias adds nothing to it, still warns, and never throws. The VS Code
  extension keeps its
  `ooxmlViewer.useGoogleFonts` setting.
- **Fixed:** in DOCX, PPTX and XLSX, text, `w:sym`/`a:sym` symbols and list
  markers in Symbol, Wingdings, Wingdings 2, Wingdings 3 and Webdings now
  render on every host (#2177). In XLSX this covers cell values (number-format
  output included), rich-text runs, text boxes and slicer labels, and
  overflow, wrapping and automatic row heights follow the symbols as drawn. Greek letters and the maths operators of Symbol, and the
  pictographs of the Wingdings/Webdings fonts, used to draw as tofu or as
  Latin letters wherever the font is missing or, like Apple's Symbol, is not
  symbol-encoded. Each code is now checked against the face that actually
  paints it: a face that draws the code keeps its own glyph, as on Windows;
  any other code becomes its Unicode character. A converted pictograph takes
  the text colour, and is never drawn as a colour emoji: where only a colour
  emoji face has it, the authored code is kept.
- **Changed: model types follow the parser JSON.** The public model types now
  describe what the parsers actually emit. This is checked in CI against the
  Rust model (`pnpm check:model-wire-drift`).
  - Fields the parser omits are optional: `ParagraphBorders` edges and
    `ShapeRun.fill` (DOCX), and `PictureElement.stroke` (PPTX).
  - Fields that can be `null` say so: DOCX `ImageRun.colorReplaceFrom` and
    the shared `TextRunData.fieldType`.
  - Names match the JSON: `ChartThreeD.view3DPresent` is now `view3dPresent`,
    and PPTX `TableCell.diagonalTL`/`diagonalTR` are now
    `diagonalTl`/`diagonalTr`.
  - Chart data-table, surface-band and inverted (negative) series fills may
    be image fills.
  - `Paragraph.endRunProperties` no longer claims a `type` discriminant.
  - Fields the parser already emitted are now declared: DOCX
    `DocParagraph.outlineLevel` and PPTX `ShapeElement.placeholderType` /
    `placeholderIdx`.
- **Fixed:** PPTX table cells now draw their diagonal borders
  (`a:lnTlToBr`/`a:lnBlToTr`). The renderer read the misnamed fields and never
  drew them. The end-of-paragraph run properties now also apply to stacked
  vertical text.
- **Fixed:** XLSX inline-string cells (`<is>`) now show their furigana when
  phonetic display is on. The parser JSON named the reading `phonetic_runs` /
  `phonetic_pr` instead of `phoneticRuns` / `phoneticPr`, so the renderer
  never received it. Shared-string cells were not affected.

## 0.89.12 — 2026-11-16

Compatible patch release. No migration is required. One Excel drawing fix:
connector shapes and arrow heads are now drawn. It is described below.

- **Excel: connectors and arrow heads:** connector shapes (`xdr:cxnSp`:
  straight, elbow and curved connectors) are now drawn, alone or inside a
  group, including horizontal and vertical ones whose extent is zero on one
  axis. Line ends (`a:headEnd` / `a:tailEnd`) are drawn on connectors, line
  shapes, callout leaders and custom-geometry lines, and the line stops at
  the arrow head instead of running through it. A stand-alone line shape
  with a zero extent on one axis is no longer dropped. Thanks to @tienhieuD
  for the contribution (#2240, #2243).

## 0.89.11 — 2026-11-14

Compatible patch release. No migration is required. One Word layout fix: a
custom footnote or endnote mark formatted as all caps or small caps no longer
stops the whole document from rendering. It is described below.

- **Word: all-caps custom footnote and endnote marks:** a footnote or endnote
  reference with a custom mark (`w:customMarkFollows`) whose run is formatted
  as all caps or small caps no longer fails layout of the whole document with
  "Text shape request does not match its full run context" (#2209).

## 0.89.10 — 2026-11-13

Compatible patch release. No migration is required. Two Word layout fixes: a
soft hyphen after a word joined with a non-breaking hyphen no longer fails
layout, and a hidden paragraph with "page break before" ahead of a text frame
or table now starts a new page as Word does. Both are described below.

- **Word: soft hyphen after a non-breaking-hyphen word:** a paragraph where a
  `<w:softHyphen/>` follows a word joined with `<w:noBreakHyphen/>` (for
  example "out-of-pocket" as Word stores it) no longer fails layout with
  "Segment measurement does not match its retained text range context". The
  error was a regression in 0.89.0 (#2193).
- **Word: page break on a hidden paragraph before a frame or table:** a
  hidden paragraph with "page break before", followed by a text frame or a
  table, now starts a new page as Word does. Reports that put each section's
  heading in a frame after such a paragraph no longer draw several headings on
  top of each other on one page. Thanks to @maurodaprotis for the contribution
  (#2195).

## 0.89.9 — 2026-11-10

Compatible patch release. No migration is required for ordinary use. Two
behaviour changes are worth checking: PowerPoint's `'skip'` mode no longer
opens a hidden slide through `goToSlide()`, hyperlinks or search, and an MCP
client that special-cases `-32602` for bad tool arguments must also handle
`result.isError`. Both are described below.

- **Word: picture watermarks with Washout:** a VML picture's brightness and
  contrast (`gain`/`blacklevel`, which Word's Watermark dialog writes for
  Washout) now fade the picture as Word does, instead of drawing it at full
  contrast over the text (#2175).
- **MCP server dependencies:** the `ooxml-mcp-server` binaries now build on
  `rmcp` 3.9 and `tokio` 1.54, which clears RUSTSEC-2026-0462 (unbounded
  response buffering in rmcp's Streamable HTTP client, which the stdio server
  does not use) and RUSTSEC-2026-0386. Tool names, descriptions, annotations,
  input properties, instructions, results and protocol-version negotiation
  are unchanged. Three details follow rmcp: `serverInfo.version` reports the
  bundled rmcp version, tool input schemas no longer carry the internal Rust
  type name as a top-level `title`, and arguments that fail to deserialize
  now return an `isError` tool result instead of a JSON-RPC `-32602` error,
  as the MCP 2025-11-25 specification asks, so the model can correct them.
  This applies whichever protocol version is negotiated; unknown tools still
  return `-32602`. Ordinary MCP clients need no changes, but a client that
  special-cases `-32602` for bad arguments must also handle `result.isError`.
  rmcp also limits an incoming message to 16 MiB and drops a larger one
  without a response, so the caller times out; the server's path-based tool
  requests are far below that.
- **PowerPoint: OLE objects converted from binary .ppt:** an embedded object
  (typically an equation) whose preview picture is stored only in the slide's
  legacy VML drawing (`p:oleObj spid` with no `p:pic`) now shows that picture.
  Layouts and masters are covered too (#2176).
- **PowerPoint: hidden slides in `'skip'` mode:** this changes the previously
  documented skip-mode behaviour, under which an explicit `goToSlide()` to a
  hidden slide was honoured. `PptxViewer` now draws a hidden slide only when
  every slide is hidden. `goToSlide()` and internal hyperlinks aimed at a hidden
  slide land on the next shown slide, else the previous one. `findText()` no
  longer matches hidden slides, so `findNext()` / `findPrev()` never open one,
  and switching into or out of `'skip'` clears the current search (#2181).
- **Excel: General numbers wider than their column:** a General-format number
  now shortens to the cell's width as Excel does, dropping rounded decimal
  places and switching to scientific notation (`3.141593`, `1.23E+14`),
  instead of losing its leading digits to clipping. When even the shortest
  form is too wide, that form is shown (clipped as before) rather than Excel's
  `#` fill. Without a width limit, General shows at most 11 characters, sign
  excluded. Wrapped cells keep wrapping, and find matches the shortened text as
  well as the full one. Numbers in other formats and dates are unchanged;
  Excel's `###` for those when too wide is planned for 0.90 (#2179).
- **Docs:** `progressiveLayout` now states that pages shown before layout
  completes are provisional. Page breaks may move and content can occasionally
  overlap, for example body text over a footer taller than the bottom margin
  (#2178). `DocxViewer` and `DocxScrollViewer` redraw every page once layout
  completes; code that calls `DocxDocument.renderPage()` directly must render
  its pages again.

## 0.89.8 — 2026-11-09

Compatible patch release. No migration is required. The document models gain
optional, additive fields (Word paragraph, settings, table and drawing-run
properties, Word shape-text-run direction and complex-script properties, and
chart secondary value-axis details); existing code is unaffected.

- **Nuxt and other bundlers that alias assets:** the render-worker URLs that
  the package emits are now dot-relative, so consumers whose bundler aliases
  asset paths (Nuxt among them) bundle the workers instead of failing to load
  them (#2134).
- **Word: right-to-left and mixed-direction text:**
  - A leading Latin label in a right-to-left paragraph stays where Word draws
    it (#2046).
  - Words that mix scripts keep their native direction across the word
    boundary (#2076).
  - Decimal tabs line up with the visual cell positions (#2070).
  - Numeric separators keep their numbers together (#2131).
  - Spaces at the end of right-to-left lines hang past the margin under every
    alignment, as in Word (#2075).
  - In compatibility mode 15, the final space of a paragraph whose run
    direction differs from the paragraph's takes part in line fitting in
    left, start, centred, right, end and lowKashida paragraphs (#2041).
  - In compatibility mode 15, soft-wrapped lines of right-to-left
    mediumKashida and highKashida paragraphs with unmarked Arabic runs count
    their line-end spaces, as Word does (#2133).
- **Word: line ends and justification:**
  - Spaces at the end of a line hang in justified, centred and right-aligned
    lines (#2013).
  - An overflowing ideographic space (U+3000) at a line end hangs in
    compatibility mode 15, and justification no longer widens U+3000
    separators between Latin words; those next to East Asian text still
    widen (#2011).
  - Justified lines ended by a manual break are stretched (#2009), and final
    lines of distributed paragraphs are set as in Word (#2010).
  - Latin lines in kashida and thaiDistribute paragraphs break at the same
    words as in Word (#2008), and thaiDistribute lines before compatibility
    mode 15 spread in proportion to the character advances (#2045).
  - Kerning now includes pairs with a space, and `w:kern` 0 turns kerning off
    (#2029).
  - Lines that fit exactly are no longer pushed down by rounding (#2102).
  - In compatibility mode 15, distributed and lowKashida lines of
    left-to-right text keep a word that slightly overflows by compressing
    the spaces between words, as justified lines do (#2072).
  - Authored spaces keep their share of justification (#2132).
- **Word: Japanese and Chinese text:**
  - Closing marks hang only where Word hangs them: never in kashida or
    thaiDistribute lines or in table cells, and at most one per line (#2038).
  - Punctuation hanging in lines that are not justified follows the
    compatibility mode (#2080).
  - Consecutive closing and opening brackets and punctuation take half a
    character cell, now for every measured pair and on lines and
    lines-and-characters grids (#2082, #2144).
  - Paragraphs with Japanese line-breaking rules turned off break as in Word.
  - On a lines-and-characters document grid, lines in compatibility mode 15
    use the full text width (#2152).
- **Word tables:**
  - Cells without authored margins use zero margins, and tables indented by a
    style are placed as in Word.
  - Centred, right-aligned and end-aligned tables ignore a direct table indent
    (#2040), and so does a negative indent on a once-nested table (#2067).
  - Auto-fit tables with automatic widths fit their content at every
    alignment (#2065).
  - The row left-margin hang also applies in older compatibility modes and
    outside the main body (#2064).
  - Tables with cell spacing are laid out as in Word (#2066).
  - When a cell repeats `w:tcMar`, the last margin wins, and a logical
    start or end margin takes precedence over left or right (#2125).
  - Chained page-breaking tables across sections settle instead of looping
    (#2012).
- **Word tabs, floats and numbering:**
  - Tab cells fit the same way on every line (#2047).
  - Text and numbering beside floating objects fit as in Word (#2054).
  - Numbered text in older documents stays aligned beside floats (#2084).
- **Word text boxes and inline objects:**
  - Text-box runs keep their direction and complex-script formatting (#2078).
  - DrawingML text-box insets start inside the outline (#2069), and vertical
    text boxes keep each inset on its physical edge, so their lines are no
    longer shorter than in Word (#2044).
  - Inline pictures and text boxes keep their frame size and line height
    (#2063).
- **Word pagination:** an empty line after a final break survives pagination
  (#2099), and progressive rendering keeps already published pages final while
  notes overflow (#2113).
- **Word footnotes and endnotes:** notes too long for one page continue on the
  next page instead of failing to render (#2061).
- **PowerPoint text colour:** text boxes, shapes and grouped text without a
  colour of their own now take the presentation's default text style colour
  through the slide's colour map, as PowerPoint does. On a master that swaps
  the text colour to light, such text is now white instead of black on a dark
  background. Text with no colour anywhere in its chain paints black, like
  PowerPoint. On masters without their own text styles, first-level titles and
  every level of subtitle and body text keep the theme text colour. Hyperlinks
  marked to use the text colour (`a14:hlinkClr val="tx"`) keep the inherited
  text colour instead of the theme hyperlink colour. Models passed directly to
  `renderSlide`, and slides from a model source such as `legacyPpt`, keep the
  0.89.7 fallback colour (#1989).
- **PowerPoint list styles:** character formatting on a list style's default
  paragraph properties (`a:defPPr`), such as bold, italic, underline, fonts,
  language or hyperlinks, no longer reaches text, as in PowerPoint (#1992).
- **Excel charts with smoothed lines:** the automatic value axis now covers the
  drawn smoothed curve, as in Excel, so a curve that overshoots its points is
  no longer clipped. On 100% stacked charts the axis widens to the next
  percent step when the curve crosses 0% or 100%, unless that bound is set in
  the chart. Thanks to @ToBeSuperior for the contribution (#1983).
- **Excel combo charts with a secondary axis:** charts whose secondary category
  axis is deleted, such as columns with a line on the secondary axis, now draw
  the secondary series against the shared categories instead of showing
  "Unsupported chart" when both groups can share one category mapping. Area
  charts with a line on the secondary value axis now draw as well. Stacked and
  100% stacked lines or areas on a secondary axis over columns scale that axis
  to their stacked values instead of the raw values. Category spacing now
  comes from the primary value axis even when the secondary value axis is
  listed first in the chart. Thanks to @ToBeSuperior for the contribution
  (#1984).
- **Fonts named like built-in object properties:** Word documents whose run
  fonts, and Excel workbooks whose Normal font, are named `constructor` or
  `__proto__` now open instead of failing with a `TypeError` (#1946).
- **Unreadable Word document body:** a DOCX whose `word/document.xml` cannot be
  parsed now opens with the "This document could not be displayed" page. Before,
  `load()` rejected with a `RangeError` because that page had a 0×0 size. It now
  uses the ECMA-376 default page size, US Letter.

## 0.89.7 — 2026-10-29

Compatible patch release. No migration is required.

- **Word documents with strongly condensed character spacing:** documents whose
  condensed character spacing is wider than a character no longer fail to load
  with "segment.measuredWidthPt must be finite and non-negative". As in Word,
  each character advances by at least zero, so over-condensed characters stack
  instead of moving text backwards (#1975). Over-condensed cursive scripts such
  as Arabic keep their joined shapes and still paint at their natural advances
  (#1981).
- **Office files written with ZIP64 local headers:** packages whose local file
  headers declare version 4.5 with a reserved ZIP64 field, while the central
  directory is classic, open again instead of being refused as not Office Open
  XML (#1976).
- **Excel frozen panes:** text overflowing from a frozen column now continues
  across the freeze line instead of being clipped there, in main-thread and
  worker mode (#1973).
- **Excel charts:** workbooks with many charts that use source-linked number
  formats load faster; each chart source worksheet is now read once instead of
  once per axis or series (#1971).
- **Legacy Word 97-2003 documents (experimental):** documents from third-party
  producers that use the invariant default language, omit the Table Normal
  style, or mark unshaded table cells with automatic colors now open instead of
  being rejected. Thanks to Vadim Kosin for the contributions (#1963, #1970).

## 0.89.6 — 2026-10-27

Compatible patch release. No migration is required.

- **Excel sheet tab colors:** sheet tab colors and other workbook colors are
  resolved to validated `#RRGGBB` values before they are used for styling;
  other color text is ignored instead of being passed through to CSS (#1957).
- **Excel merged cells:** workbooks with repeated or overlapping `mergeCell`
  entries no longer freeze the page; merge handling now scales with the
  distinct cells covered (#1958).
- **Word VML pictures with tight or through wrapping:** floating VML pictures
  with `<w10:wrap type="tight"/>` or `"through"` are painted again, and text
  wraps around their `wrapcoords` polygon. Wrap polygon parsing (VML
  `wrapcoords` and DrawingML `wp:wrapPolygon`) is bounded to the vertex limit
  regardless of input size (#1959).

## 0.89.5 — 2026-10-26

Compatible patch release. No migration is required.

- **Word progressive layout:** documents whose sections have page borders and
  a page- or margin-relative floating picture with text wrapping load again
  with `progressiveLayout: true` instead of failing with "Page-border
  finalization requires explicit section-owned page identity" (#1949).
- **Word SVG pictures in worker mode:** an SVG picture whose aspect ratio
  differs from its frame no longer fails `load()` with
  `ooxml-decoded-image-limit` in `mode: 'worker'`; worker and main-thread modes
  now apply the same image budget, which still rejects genuinely oversized
  images (#1950).

## 0.89.4 — 2026-10-25

Compatible patch release. No migration is required.

- **XLSX worker scrolling:** in `mode: 'worker'`, `XlsxViewer` and
  `XlsxSheetViewer` keep repainting during continuous scrolling instead of
  freezing until scrolling stops (#1938).
- **XLSX selection and overlays:** drag-selection keeps extending while the
  viewer auto-scrolls in worker mode, and `onViewportChange` fires once when a
  delayed worker frame moves the displayed cell geometry, so overlays placed
  from `getCellViewportRect` follow it.

## 0.89.3 — 2026-10-24

Compatible patch release. No migration is required.

- **Word pagination:** multi-column documents place footnotes, document-end
  endnotes and their separators more faithfully. Paragraph endnotes continue
  across pages, and list markers no longer add excess line height in affected
  compatibility modes (#1921, #1932, #1933, #1935).
- **Word frames and wrapping:** paragraph text frames retain inherited spacing
  and placement, and zero-size drawing anchors preserve authored text wrapping
  (#1921, #1931).
- **Smaller downloads:** shrink parser downloads for DOCX, XLSX and PPTX and
  reduce JavaScript build overhead, while preserving public APIs and loading
  behavior (#1914, #1936).

## 0.89.2 — 2026-10-21

Compatible patch release. No migration is required.

- **Office file compatibility:** more converter-generated DOCX, XLSX and PPTX
  files now open successfully. ZIP integrity checks and resource limits remain
  enforced (#1924, #1927).
- **XLSX loading:** destroying a viewer while its first worksheet preview is
  loading no longer causes an unhandled promise rejection (#1923, #1925).
- **Chart data tables:** date-axis charts retain their date labels and place
  data tables separately below the plot, including charts with secondary value
  axes (#1926).

## 0.89.1 — 2026-10-20

Compatible patch release.

- **XLSX viewer limits:** `XlsxViewer` and `XlsxSheetViewer` now forward
  `xlsxWorksheetLimits` (and every other load option) when they load a file
  themselves, so a configured worksheet limit applies as it does with
  `XlsxWorkbook.load` (#1917).
- **XLSX viewer chrome:** the sheet-list popover opens at the same place from
  either sheet-tab scroll button (mirrored in right-to-left sheets), and
  whole-row/column selection borders beside the headers sit on the grid line
  like ordinary cell selections.
- **WMF text:** metafile text records (for example MathType equations) render
  with MS-WMF text semantics: alignment, spacing, background, clipping,
  escapement, character-set decoding and Symbol fonts, including joined
  Arabic text and right-to-left ordering.
- **Experimental legacy DOC:** documents with custom footnote reference marks,
  empty-paragraph note separators and per-cell table border colours now open.

## 0.89.0 — 2026-10-19

Compatible minor release laying out documents from the host's installed fonts
and Windows Office rules, rendering full picture effects, speeding up first
display, hardening parsing, and adding optional experimental legacy Office
reading.

- **Word layout from the host font:** lines are sized from the installed face
  that paints each run (including absent authored faces and empty paragraph
  marks), and DOCX/XLSX layout no longer depends on the viewer OS; where Word
  for Windows and Mac differ on identical font data, Windows is followed.
- **Windows Word rules:** single-sample constants were replaced with rules
  measured against Windows Word: East Asian/Latin automatic spacing, justified
  compression and kerning, line-grid snapping, blank-header reserve, page-top
  spacing, footnote stacking, collapsed table rules, and page-anchored floating
  tables that flow by their anchor. Picture bullets, picture brightness and
  contrast, grouped VML, inline groups, rotated text boxes, numbering levels,
  and text boxes in headers, footers and notes (including PAGE fields) now
  render as authored.
- **picture effects and fills:** the full DrawingML picture-effect chain renders
  in DOCX, XLSX and PPTX, together with path gradients, preset patterns, WMF
  clipping, Office-sized line ends and LZW-compressed TIFF strips (optional
  codec). Tiled chart picture fills with huge offsets no longer hang.
- **PowerPoint text:** faces, sizes and paragraph spacing follow the list-style
  chain, built-in text styles, font alignment, compatible line spacing,
  per-language theme fonts and stacked vertical WordArt; table styles, theme
  overrides and equation fallbacks match PowerPoint more closely, and
  zero-height text-less shapes render as rules.
- **Excel sheets:** column widths derive from the first font; table and
  PivotTable style font colours, time-only and fractional-second formats,
  one-cell-anchored pictures and cached `TODAY()`/`NOW()` values display as
  Excel saved them. The viewer adds a sheet list popover, whole-row/column
  selection outlines and multi-band resizing; `XlsxSheetViewer` gains
  `minRows`, `minCols`, `marginRows` and `marginCols`, and `xlsxWorksheetLimits`
  adjusts worksheet budgets per load.
- **charts:** box-and-whisker, histogram and Pareto ChartEx charts follow Office
  aggregation, binning and paint order; date and time axis labels use the
  worksheet formatter; chart category, value, legend, data-table, title and
  text-box labels now keep authored line breaks.
- **faster first display:** XLSX paints the first viewport before the worksheet
  pull completes, PPTX regains its pre-v0.88.0 first-display speed, DOCX
  main-mode layout is sliced to keep the UI responsive with lower retained
  heap, and CJK line breaking is linear.
- **hardening:** parser amplification and input-sized allocations are bounded,
  parser and image budgets fail closed with messages naming the resource and
  stage, Markdown output escapes document text, the MCP server and VS Code
  webview confine file access, and the Rust zip dependency was upgraded for
  published advisories.
- **experimental legacy Office add-on:** the new `@silurus/ooxml-legacy-office`
  package reads a supported subset of `.doc`, `.xls` and `.ppt` directly into
  the existing viewers. Import `legacyDoc` from
  `@silurus/ooxml-legacy-office/doc` and pass `{ legacyDoc }` (likewise
  `legacyXls`, `legacyPpt`; `createLegacyDoc(...)` etc. for custom asset URLs).
  Its version must match `@silurus/ooxml` exactly; unsupported input rejects.
- **compatibility:** no option or method is removed or renamed, and no migration
  is required. Applications that branch on `OoxmlError.code` should handle the
  new codes `not-ooxml`, `unsupported-image-effect`, `invalid-numbering` and
  `unsupported-content`. Rendering changes are intentional for affected
  documents.

## 0.88.0 — 2026-09-21

Compatible minor release improving classic chart fidelity across Word, Excel and
PowerPoint while making complex Word pagination safer and more faithful.

- **classic Office charts:** apply the built-in style range 1 through 48 with
  host-specific chart frames, automatic text contrast, series and point
  styling, picture fills, markers, labels, legends, axes and three-dimensional
  surface effects while preserving authored formatting and linked styles.
- **bounded Word pagination:** stop keep-with-next preflight once a group cannot
  fit on a fresh page, keep paragraph acquisition within a bounded working set,
  and report non-convergence instead of allowing pathological repeated work to
  exhaust browser or Node memory.
- **more faithful Word styling:** apply default paragraph and table style
  inheritance for every valid on/off form.
- **steadier presentation and spreadsheet viewing:** preserve an SVG image fill
  when its compatibility raster is unavailable, prepare the selected regional
  CJK fallback consistently during main-thread PowerPoint loading, and let the
  Excel zoom slider settle naturally on 100% when dragged nearby.
- **compatibility:** no public option or method is removed or renamed, and most
  Viewer integrations require no migration. Rendering changes are intentional
  for affected documents. Custom renderers that exhaustively match the public
  low-level chart model should account for added optional style/effect metadata
  and image-capable fill values.

## 0.87.0 — 2026-09-13

Compatible minor release making CJK fallback selection more predictable while
tightening several loading and navigation edge cases.

- **regional CJK fallback:** DOCX, XLSX and PPTX loads can select SC, TC, HK,
  JP or KR fallback forms explicitly, or derive them once from the host
  language. Authored font regions and document language evidence retain
  priority, and only ambiguous Han text uses the selected fallback.
- **consistent progressive completion:** DOCX and PPTX progressive loads now
  call `onLayoutComplete` exactly once after every successful load, including
  small files that finish before `load()` returns. Pre-publication failures
  still reject `load()` directly.
- **steadier viewing and opening:** programmatic DOCX/PPTX navigation remains on
  the requested page or slide when the browser rounds a fractional scroll
  position; otherwise valid OOXML packages can open when duplicate ZIP headers
  differ only in DOS timestamp metadata; and an empty anchored DOCX run no
  longer fails intrinsic-width measurement.
- **compatibility:** no option or method is removed or renamed. Existing
  applications require no migration. For deterministic ambiguous-Han glyphs
  across browsers, locales and Node hosts, set `cjkFallback` explicitly rather
  than relying on the new `auto` default.

## 0.86.1 — 2026-09-06

Compatible patch release improving older PowerPoint compatibility, curved-text
layout, Word pagination fidelity, and rendering resource bounds.

- **older PowerPoint fidelity:** legacy reflected text, preset shapes, diagram
  fallbacks, table fills and borders, authored row heights, and inherited text
  colors now follow the saved presentation more closely.
- **curved PowerPoint text:** Follow Path WordArt uses concentric per-line paths,
  keeps authored Latin hyphens as valid wrap points in ordinary text, and avoids
  overlap or excessive rotation in no-wrap curved text.
- **resilient presentation loading:** primary slides use a measured complexity
  allowance for dense but valid content while dependency parts retain their
  stricter limit, and file opening uses the same modern loading indicator as the
  rest of the viewer.
- **resolved Word font metrics:** CJK line allocation is derived from the font
  resource actually selected by the browser or embedded in the document. This
  removes the previous Meiryo-only resource override without guessing a
  substitute when the authored font is unavailable.
- **Word page fields:** complex fields whose markers share a run preserve their
  authored order, so page-dependent footer values such as page numbers remain
  visible after pagination.
- **bounded rendering work:** crafted EMF path brackets, hyphen-rich curved text,
  and empty WordArt lines can no longer multiply Canvas work beyond the
  renderer's established resource envelope.
- **compatibility:** no existing option or method is removed or renamed, and no
  application changes are required.

## 0.86.0 — 2026-09-05

Compatible minor release improving PowerPoint text fidelity, Markdown review
workflows, and resilience when opening varied Excel files. A small delimited-text
preview convenience is included for applications that already use the sheet
viewer.

- **PowerPoint text fidelity:** explicit percentage line spacing and tall
  fallback-font metrics now keep top-anchored, auto-fit text closer to
  PowerPoint, while multiline and mixed CJK/Latin text retain more natural
  spacing and wrapping.
- **Markdown review workflows:** DOCX, XLSX and PPTX exports collect review
  comments and replies in a final quoted appendix, separate from document text;
  PowerPoint speaker notes remain with their slide.
- **safer Markdown projection:** DOCX and PPTX enforce one bounded output budget,
  including deeply nested review threads and the combined presentation body and
  comments.
- **steadier Excel viewing:** model-backed workbooks, legacy dialog sheets,
  unsupported TIFF pictures and compatible ZIP descriptors no longer prevent
  otherwise usable sheet content from opening.
- **delimited-text preview:** `XlsxSheetViewer` can display CSV, TSV or another
  explicitly selected single-character delimiter as authored text. This is a
  small preview convenience; `XlsxWorkbook` and `XlsxViewer` remain OOXML-only.
- **compatibility:** no viewer option or method is removed or renamed. Existing
  viewer integrations require no migration. Applications that parse generated
  Markdown should account for review comments moving to the final appendix.

## 0.85.3 — 2026-09-04

Compatible patch release improving progressive Word opening, PowerPoint text
alignment, underline continuity, and worker-mode first paint.

- **progressive Word opening:** safe provisional page prefixes are published
  while header and footer pagination converges, so later pages keep arriving
  without requiring the reader to scroll. The authoritative final layout still
  replaces provisional pagination atomically.
- **stable worker first paint:** DOCX and PPTX scroll-viewer loads wait for the
  current opening page or slide bitmap, preventing a transient browser-default
  canvas from becoming visible before the real content.
- **PowerPoint text placement:** `spAutoFit` text uses resolved browser font
  metrics when a saved shape height is stale, preserving top alignment for
  large-format slides without changing fixed-size or explicitly spaced text.
- **continuous Word underlines:** adjacent underlined runs whose shared boundary
  differs only by floating-point roundoff paint as one continuous underline,
  while authored gaps remain visible.
- **compatibility:** no existing option or method is removed or renamed, and no
  application changes are required.

## 0.85.2 — 2026-09-03

Patch release restoring smooth progressive viewing in worker mode and fixing
large-image decoding, PowerPoint placeholder alignment, and provisional Word
pagination.

- **responsive progressive viewing:** Try Yours continues loading later pages
  while idle, updates page totals as pages arrive, and starts image decoding
  without waiting for whole-document raster inspection.
- **large-image reliability and clarity:** decoded raster dimensions now match
  the two-axis resource plan, avoiding false decoded-image-limit failures for
  poster-sized slides while preserving native image detail when it fits the
  configured budget.
- **PowerPoint text placement:** placeholder text boxes inherit their vertical
  anchor from the matching layout placeholder, preventing top-aligned text from
  appearing at the bottom of large slides.
- **stable Word pagination:** documents whose header or footer reserve is still
  converging no longer publish a transient page assignment that can briefly
  place the next page's content on the previous page.
- **Try Yours defaults:** comments are hidden in the public file preview.
- **compatibility:** no existing option or method is removed or renamed, and no
  application changes are required. The optional image resolution policy can be
  set to `display`; its default remains `native-if-fit`.

## 0.85.1 — 2026-09-02

Compatible patch release restoring fitted viewing after zoom and preventing a
floating-point edge case from rejecting Word tables that fit on the page.

- **fitted zoom:** after zooming into poster-sized PPTX slides or DOCX pages,
  zooming out can return to the original fit-to-viewport scale even when that
  scale is below the configured manual zoom minimum.
- **mixed Word page sizes:** fit-to-width uses the widest page in the document,
  and progressive rendering refits when a wider page becomes available, without
  leaving an avoidable horizontal scrollbar.
- **Word table stability:** tolerate single-ULP arithmetic drift when a table
  fragment exactly meets a page boundary, avoiding a false non-convergence
  error while retaining strict handling for genuine overflow.
- **compatibility:** no existing option or method is removed or renamed, and no
  application changes are required.

## 0.85.0 — 2026-09-02

Compatible minor release making image-heavy Office files more reliable while
improving rendering fidelity and stability across regular and worker modes.

- **large images:** open DOCX, XLSX and PPTX files whose high-resolution source
  images would previously exceed the decoded-image limit. Oversized rasters are
  prepared for the current display size, and zooming can request a sharper
  result without retaining unnecessary source pixels.
- **configurable image policy:** add the shared `imageResources` option for
  applications that need a different decoded-image budget or strict rejection.
  Non-disableable source, dimension and per-image safety limits remain in place.
- **broader TIFF support:** render bounded bilevel, grayscale, RGB, RGBA,
  process-CMYK and CCITT Group 4 TIFF images through the existing optional TIFF
  entry, including display-sized output for Office image paints.
- **worker reliability:** keep SVG images, PowerPoint text and styled Excel
  sheets consistent between regular and worker rendering, with clearer image
  and worksheet diagnostics.
- **PowerPoint viewing:** keep the visible slide anchored while zoom settles,
  including at maximum zoom, and improve placeholder formatting, built-in table
  styles and several chart layouts.
- **Word fidelity:** retain page-dependent fields without cached results and use
  Word-compatible default font intent for Latin and complex-script text while
  preserving authored and font-table choices.
- **compatibility:** no existing option or method is removed or renamed. Most
  applications require no source changes. When the optional TIFF codec is not
  enabled, the document remains viewable and the affected image is shown as an
  unavailable-image placeholder.

## 0.84.1 — 2026-09-01

Compatible patch release tightening the Word compatibility boundaries introduced
in 0.84.0, with no integration changes.

- **legacy text-box margins:** honor authored VML text-box insets even when a
  document also contains the legacy automatic-inset marker, matching Word's
  documented behavior.
- **table row layout:** limit the observed Word page-break adjustment to the
  verified paragraph cases and restore the previous behavior for other table
  layouts.
- **compatibility:** no option, method or existing default is removed or
  renamed. No application migration is required from 0.84.0.

## 0.84.0 — 2026-09-01

Compatible minor release adding opt-in TIFF image rendering across Word, Excel
and PowerPoint files.

- **TIFF images:** render the supported uncompressed, 8-bit, chunky
  process-CMYK TIFF 6.0 image class in DOCX, XLSX and PPTX, in both main and
  worker modes. Unsupported TIFF classes fail closed without aborting the
  surrounding document render.
- **opt-in package boundary:** expose one shared `@silurus/ooxml/tiff` entry and
  one `tiff` option across all three format viewers and document engines. The
  implementation remains outside default main-mode format graphs when omitted.
- **full-featured first-party viewers:** enable TIFF alongside the other
  first-party optional renderers in Try Yours and the VS Code extension.
- **Word layout fidelity:** preserve authored inner margins in legacy text
  boxes, and keep a multi-cell table row together when the remaining page has
  no legal break point shared by every unfinished cell.
- **compatibility:** no existing option, method or default is removed or
  renamed. Applications only need to import the new module when TIFF images are
  required.

## 0.83.2 — 2026-09-01

Compatible patch release improving zoom controls and Word compatibility, with
no integration changes.

- **consistent zoom steps:** Ctrl/Command + mouse-wheel zoom now advances by
  the same percentage steps as the viewer controls across Word, Excel and
  PowerPoint, including the VS Code extension.
- **Word legacy layout:** retain positioned VML content, its authored wrapping,
  and field-result formatting more faithfully so older Word documents keep
  their intended page composition.
- **compatibility:** no option, method or existing default is removed or
  renamed. No application migration is required from 0.83.1.

## 0.83.1 — 2026-08-30

Compatible patch release adding native text selection inside PowerPoint tables
and keeping shared Word viewer state coherent, with no integration changes.

- **PowerPoint table text selection:** select and copy partial text inside table
  cells through the existing transparent native-selection layer, including
  tables whose graphic frames are rotated or flipped. Find results remain
  bounded to individual cells instead of crossing cell boundaries.
- **Word shared-document state:** keep `DocxViewer` and `DocxScrollViewer`
  synchronized when multiple viewers borrow the same document and its tracked-
  changes or field-date layout variant changes, including main and worker modes.
- **release reliability:** make manual npm publication retries verify and reuse
  an existing immutable version tag, with additional test scheduling headroom
  reserved for explicit retries.
- **compatibility:** no option, method, or existing selection behavior is
  removed or renamed. No application migration is required from 0.83.0.

## 0.83.0 — 2026-08-28

Minor release making large Word documents and PowerPoint presentations useful
sooner, while improving Word review output and PowerPoint font fidelity.

- **progressive Word and PowerPoint viewing:** add opt-in `progressiveLayout`
  to the single-canvas Viewers, virtualized ScrollViewers, and document engines
  in main and worker modes. Opening pages or slides can render while the rest of
  the file is prepared, with a shared completion lifecycle and
  `waitUntilLayoutComplete()` for operations that require the final layout.
- **stable progressive interaction:** preserve the user's scroll position and
  visible content while Word pagination grows, keep the final PowerPoint slide
  count and scroll extent stable from first paint, and show loading states for
  slides that are not ready yet.
- **Word layout performance:** eliminate repeated acquisition and serialization
  work in large documents, especially for tables spanning many pages, without
  introducing a second or approximate pagination path.
- **Word tracked changes:** add an opt-in `showTrackedChanges` markup view with
  author-coloured underlines, strikethroughs, and margin change bars. The
  accepted final state remains the default.
- **PowerPoint fidelity and interaction:** use presentation-embedded fonts in
  both rendering modes and keep overflowing slide text selectable outside its
  authored shape bounds.
- **Word correctness and viewer stability:** prevent empty continuous-section
  transitions from skipping an authored page number, keep the visible page
  anchored when zoom settles, and preserve a page's logical size when worker
  bitmap resolution is constrained. Long web addresses now wrap within the
  page instead of leaving unnatural gaps or being clipped at the edge.
- **site and viewer polish:** preserve live viewers across browser back/forward
  navigation, use worker-progressive DOCX and PPTX viewers in Try Yours, and
  keep equations and other enabled optional renderers available there; also
  avoid showing a default focus outline around the XLSX canvas.
- **compatibility:** no existing option is removed or renamed, and progressive
  layout and tracked-change markup remain opt-in. No source migration is
  required. Presentations that contain embedded fonts now use them
  automatically, improving fidelity for those files.

## 0.82.1 — 2026-08-26

Compatible patch release improving Word and PowerPoint layout reliability,
comment-margin scrolling, and the bundled VS Code viewing experience without
changing the 0.82 public integration contract.

- **Word table pagination:** defer a trailing partial row that has not emitted
  content when a vertically merged row group outgrows the remaining page band,
  preventing repeated admission of the same over-page fragment. (#1373)
- **PowerPoint baseline text:** render non-zero DrawingML baseline runs at the
  Office-observed glyph scale while retaining authored line geometry, avoiding
  citation-only lines near a wrap boundary. (#1376)
- **comment margins:** omit the inter-card gap after the final built-in comment
  card so a bottom-aligned card does not create a small nested scroll range.
- **VS Code extension:** enable the first-party ChartEx, 3-D chart, and offline
  Region Map renderers for DOCX, XLSX, and PPTX webviews.
- **site and integration guidance:** preserve WASM-backed viewer initialization
  in the production site, bring framework examples to the current 0.82 line,
  and document host-controlled light and dark XLSX viewer chrome.
- **package declarations:** align the published Node entry's declaration build
  aliases with its existing typecheck boundary so the ESM package emits the
  complete Node declaration graph.
- **compatibility:** no application or API migration is required from 0.82.0.

## 0.82.0 — 2026-08-26

Minor release adding read-only review information across Word, Excel, and
PowerPoint while keeping application-owned workflows outside the Viewer.

- **built-in comments:** add opt-in DOCX and PPTX comment margins and retain the
  established XLSX cell-anchored presentation. Cards, markers, resolved-thread
  filtering, author colors, zoom, RTL placement, and keyboard access share one
  cross-format interaction model.
- **application-owned comment UI:** expose format-scoped comment retrieval,
  target geometry, selection context, and `goToComment()` navigation for DOCX
  pages, XLSX sheets, and PPTX slides. Applications can build independent
  lists or fully custom overlays without adopting the built-in cards.
- **Word tracked changes:** retain body-story insertion, deletion, and move
  records as detached data while rendering the accepted final state. Tracked
  changes remain separate from comments and have no built-in markup UI.
- **integration boundary:** keep comment parsers, models, and primitive APIs in
  the base format entries while loading the built-in DOM presentation only when
  needed. Stable classes and CSS custom properties cover ordinary visual
  customization; custom structure remains application-owned.
- **viewer composition:** share the focused main/worker paint boundary between
  the single-canvas and virtualized DOCX/PPTX viewers, preserving the primitive
  Viewer foundation for custom scroll or presentation shells.
- **performance and reliability:** cache virtual-scroll geometry, bound sparse
  DOCX anchor resolution, deduplicate PPTX target queries, and make asynchronous
  XLSX/PPTX comment navigation fail closed and latest-request-wins.
- **documentation:** publish live built-in and custom-list examples for all
  three formats, symmetric review-data API guidance, and current production
  bundle measurements.

## 0.81.0 — 2026-08-25

Minor release expanding Microsoft ChartEx support and improving chart fidelity
across Word, Excel, and PowerPoint. Applications that display ChartEx charts
must opt in to the new module; classic charts remain built in.

- **ChartEx migration:** move waterfall, histogram, Pareto, funnel,
  box-and-whisker, treemap, and sunburst rendering to the tree-shakeable
  `@silurus/ooxml/chart-ex` entry. Pass `chartEx` to DOCX, XLSX, or PPTX viewers
  that need these chart families.
- **chart fidelity:** preserve more authored Chart Style, Chart Color, fill,
  line, marker, axis, legend, label, data-table, visible-source, and plot-area
  semantics through the shared classic and ChartEx pipeline.
- **3-D charts:** improve Bubble3D material and series precedence, axis and
  gridline ownership, Surface wireframes, and projected picture fills,
  including crop, tile, stack, wall, and reversed-axis behavior.
- **host integration:** apply the shared chart behavior consistently in DOCX,
  XLSX, and PPTX main and worker rendering, while keeping ChartEx outside the
  default main-mode import closure.
- **Word layout:** exclude truly empty unnumbered cell paragraphs from AutoFit
  content width while retaining authored spaces and non-breaking spaces, and
  end horizontal snap-grid underlines at the terminal glyph ink.
- **documentation:** add the ChartEx migration announcement and maintain current
  bundle-size measurements on the independent bundle-size page.

## 0.80.3 — 2026-08-25

Patch release improving Word list resilience and production worker compatibility
without changing the 0.80 public integration contract.

- **Word numbering resilience:** keep list bodies at the authored paragraph
  start when `nothing` or `space` suffixes remain inside a hanging-indent region,
  avoiding a non-negative layout invariant failure. (#1366)
- **production worker compatibility:** resolve the optional MathJax asset in the
  main realm so emitted render-worker assets contain no inner `import.meta`,
  including when rebundled by Next.js 14 and webpack. (#1367)
- **compatibility:** no application or API migration is required from 0.80.2.

## 0.80.2 — 2026-08-18

Compatible patch release improving Office document fidelity and navigation
without changing the 0.80 public integration contract.

- **Excel chart fidelity:** improve authored date axes, grouped and stacked
  bar scales, 3-D Surface geometry and materials, classic tick placement,
  theme-derived axis widths, and multi-level category separators.
- **Excel navigation:** follow internal hyperlinks to direct cell references,
  ranges, and in-scope defined names, switching sheets when necessary.
- **Word pagination resilience:** preserve completed pages when an unsupported
  later section flow cannot be placed, while retaining a source-bound
  diagnostic for the unsupported content.
- **compatibility:** no application or API migration is required from 0.80.1.

## 0.80.1 — 2026-08-17

Patch. Corrects numeric axis-label spacing across authored chart families
without changing the 0.80 public integration contract.

- **scatter charts:** place numeric labels beyond authored outward tick marks
  instead of allowing major ticks to enter or touch adjacent glyphs.
- **3-D charts:** keep value and category labels clear of projected tick marks
  while preserving the established Office-compatible axis spacing.
- **ChartEx axes:** use an axis-relative label offset for histogram,
  box-and-whisker, and Pareto value axes instead of scaling the offset with the
  label font size.
- **compatibility:** no application or API migration is required from 0.80.0.

## 0.80.0 — 2026-08-16

Compatible minor release. Completes built-in renderer parity between the
existing main-thread and worker rendering modes across DOCX, XLSX, and PPTX.

- **worker renderer parity:** equations, authored 3-D charts, and country-level
  Region Maps now use the same `math`, `threeD`, and `regionMap` injection
  options in main and worker modes.
- **production-safe workers:** publish self-contained render workers and carry
  consumer-resolved assets such as MathJax across the worker boundary, including
  applications that rebundle the packages with Vite.
- **equation quality:** use one bounded Canvas raster path in Window and Worker
  contexts, with staged high-resolution reduction for cleaner equation output.
- **integration guidance:** add worker file-upload examples and document how to
  choose between main and worker rendering, including responsiveness, download,
  frame-transfer, browser-support, and custom-renderer trade-offs.
- **compatibility:** main mode remains the default and existing applications do
  not require migration. DOCX content requiring browser-only vertical-glyph
  selection automatically falls back to effective main mode for correct shaping.

## 0.79.1 — 2026-08-15

Patch. Corrects authored chart labels, legend frames, and automatic worksheet
row heights without changing the 0.79 public integration contract.

- **data labels:** keep series-local label settings on their authored series,
  and apply value-axis display units consistently to generated value labels in
  classic, ChartEx, and optional 3-D chart paths.
- **trendline labels:** align automatic equation and R² blocks with Excel's
  plot-relative placement while preserving authored manual layouts.
- **legend frames:** retain explicit solid legend fills and outlines, including
  DrawingML theme color transforms, across DOCX, XLSX, and PPTX chart hosts.
- **worksheet row heights:** auto-fit rows that omit an authored `ht` to wrapped,
  rich, rotated, or larger text while preserving explicit heights and excluding
  merged cells, matching Excel's display behavior. (#1260)
- **compatibility:** no application or API migration is required from 0.79.0.

## 0.79.0 — 2026-08-14

Compatible minor release. Adds opt-in advanced chart renderers and completes a
specification-first fidelity audit across charts hosted by Word, Excel, and
PowerPoint.

- **optional 3-D charts:** add the tree-shakeable `@silurus/ooxml/three-d`
  entry, using one homogeneous model-space camera for chart walls, axes, grids,
  labels, and bounded meshes. It supports cartesian and pie 3-D families plus
  authored box, cylinder, cone, cone-to-max, pyramid, and pyramid-to-max bar
  shapes. Applications opt in on the main thread; existing integrations retain
  the 2-D fallback.
- **offline Region Maps:** add the tree-shakeable
  `@silurus/ooxml/region-map` entry for country-level ChartEx world maps using
  pinned public-domain Natural Earth geometry. Authored projections, theme
  colors, and two/three-stop value ramps are retained; unsupported cached or
  sub-country views fail closed without network access.
- **shared chart fidelity:** preserve more authored axis, title, rich-label,
  legend, point, line, fill, and Chart Style properties through the shared
  parser/model/renderer pipeline. Automatic linear axes, explicit bounds,
  major/minor ticks, plot margins, secondary axes, and legend layout now use
  common bounded policies across classic and ChartEx families.
- **specialized chart families:** improve waterfall connectors and labels,
  Pareto and histogram axes, box-and-whisker geometry, treemap and sunburst
  hierarchy labels, funnel, bubble, line, area, combo, and chart-sheet layout.
  XLSX chart sheets and absolute chart anchors are retained.
- **bounded work and package boundaries:** cap expanded 3-D primitives,
  hierarchy/data-label work, map rows, ticks, and parser caches. The 3-D camera,
  mesh code, and geographic asset remain outside ordinary DOCX/XLSX/PPTX entry
  graphs unless explicitly imported.
- **site and compatibility:** the API reference and Try Yours demo expose the
  optional renderers consistently across all three host formats. No existing
  option is removed or renamed; add-ons are required only for their authored
  chart families.

## 0.78.1 — 2026-08-12

Patch. Fixes a DOCX pagination regression introduced in v0.78.0 without
changing the 0.78 public API.

- **Word table pagination:** keep text in narrow table cells on the same pages
  as Word when full-width spaces participate in East Asian line layout. This
  prevents the end of a label from moving unexpectedly to the next page.
- **authored paragraph spacing:** preserve intentional blank space created by
  consecutive full-width spaces instead of collapsing it during line layout.
- **compatibility:** no migration or application changes are required when
  upgrading from v0.78.0. (#1226)

## 0.78.0 — 2026-08-12

Compatible minor release. Improves chart rendering across Office formats and
adds Excel-style multiple-area selection to worksheets without requiring
application changes.

- **chart fidelity:** render authored axes, ticks, chart and plot backgrounds,
  labels, legends, pattern fills, percentage stacking, and series geometry more
  like Office across DOCX, XLSX, and PPTX. (#1196, #1219)
- **modern charts:** improve waterfall, box-and-whisker, treemap, bubble, pie,
  scatter, area, and mixed chart layouts, including linked Chart Styles and
  Chart Colors. (#1196, #1219)
- **XLSX multiple selection:** use Ctrl on Windows/Linux or Command on macOS to
  add cell, row, or column areas while preserving the active cell and configured
  selection color without doubled borders between adjacent areas. (#1194, #1219)
- **worksheet interaction:** keep overflowing cell text visible across the
  virtualized viewport and improve outline controls, collapse scrolling, frozen
  pane boundaries, and focus presentation. (#1219)
- **compatibility:** no migration is required; existing viewer setup,
  single-area selection, and public APIs remain supported.

## 0.77.1 — 2026-08-11

Patch. Improves shared DrawingML fidelity and PowerPoint rendering without
changing the 0.77 public API.

- **shared DrawingML geometry and styles:** evaluate custom-geometry guides and
  quadratic Bézier paths consistently in DOCX, XLSX, and PPTX; preserve theme
  fill and line recipes, chart color-map overrides, and complete linear/path
  gradient geometry instead of flattening them during parsing. Theme fragment,
  relationship, raster-tile, and projected-effect work remains bounded for
  untrusted documents. (#1209, #1210, #1212, #1213)
- **PowerPoint themes, charts, and tables:** resolve theme backgrounds, image
  fills, tint/shade transforms, hidden layout graphics, chart series and axis
  defaults, table banding, text roles, bullets, borders, gradients, and vertical
  cell content more like PowerPoint. (#1188–#1202, #1204, #1206, #1212, #1213)
- **PowerPoint effects and 3-D:** compose shadows, reflections, soft edges,
  callout leaders, arrowheads, picture effects, bevels, extrusion colors, and
  projected 3-D silhouettes from the complete painted object. Effect surfaces
  use conservative bounds and allocation limits, and floor reflections keep a
  sharp contact edge while blur increases with distance. (#1203, #1205,
  #1207–#1211, #1214–#1217)
- **layout correctness and verification:** ignore terminal paragraph whitespace
  that would create a spurious continuation line, preserve inherited bullet and
  auto-number formatting, and verify the cross-format renderer changes against
  the complete private regression corpus using v0.77.0 as the baseline.
  (#1193, #1198, #1204, #1213)

## 0.77.0 — 2026-08-10

Breaking minor release. Unifies read-only selection and integration context
across DOCX, XLSX, and PPTX; lets applications identify selected document
elements and context-menu targets; and connects the active VS Code preview to
the OOXML MCP server. See the
[v0.77 migration guide](https://ooxml.silurus.dev/announcements/v077-migration-guide/)
for every removed or renamed API.

- **Excel-compatible XLSX selection:** replace the lossy range-only
  compatibility API with `setSelection()`, `selectionState`, and
  `onSelectionStateChange()`. The canonical state keeps selected areas,
  ActiveCell, and the Shift-extension anchor separate, supports multiple areas,
  and preserves row, column, whole-sheet, RTL, clipboard, keyboard, pointer,
  and programmatic behavior. (#1176)
- **cross-format selection context:** expose bounded, detached text, cell-range,
  and chart/picture/shape context through `getSelectionContext()` and the common
  `onSelectionContextChange` callback. Optional `enableElementSelection` adds
  read-only object selection with a visible outline in DOCX, XLSX, and PPTX;
  `onContextMenu` provides the original browser event plus a lazy asynchronous
  target lookup. The official site includes matching three-format demos and
  browser-integration guidance. (#1181, #1182)
- **VS Code and MCP integration:** add an authenticated loopback bridge from the
  active OOXML preview to one `ooxml_get_active_context` tool, including local
  document identity and bounded selected content. Consolidate strict-subset
  DOCX, XLSX, and PPTX tools, validate the bridge payload and lifecycle, and
  document the Copilot-specific active-context path separately from standalone
  path-based MCP use. (#1182)
- **predictable asynchronous errors:** Promise-returning Viewer and headless
  operations now reject their Promise on failure even when `onError` is set;
  `onError` remains for later Viewer-managed work that has no Promise to await.
  Initial scroll-window and presentation-media work follows the same rule.
  (#1182)
- **public API cleanup:** remove the legacy XLSX selection names, no-op rendering
  options, internal worker transport types, and exact aliases that duplicated a
  canonical type. Narrow borrowed and operation-specific options, export every
  reachable public type, forward Viewer passwords correctly, and align the Node
  and Markdown input contracts with their documented binary inputs. Migration
  tables cover each source change without temporary duplicate APIs. (#1182)
- **package guidance and regression evidence:** clarify npm unpacked size versus
  the assets reachable from each format entry, keep the optional MathJax engine
  separately lazy-loaded, and verify the complete private DOCX/XLSX/PPTX corpus
  against the previous renderer with pixel-identical output. (#1180, #1182)

## 0.76.2 — 2026-08-08

Patch. Improves Word-compatible text and table layout, extends spreadsheet
selection beyond the visible viewport, and hardens packaging and public demos
without changing the 0.76 public API.

- **docx typography and tabs:** implement document-grid character pitch,
  tab-stop, decimal-tab fallback, and right-indent adjustment through the
  canonical retained layout pipeline; retain Normal-style typography and font
  alternate-name metadata; and honor `balanceSingleByteDoubleByteWidth` for the
  specification-defined single/double-byte ratio plus narrowly registered
  Office behavior for ASCII/CJK grid deltas and authored space sequences.
  Measurement, wrapping, intrinsic sizing, selection geometry, RTL placement,
  and paint now consume the same retained width authority. (ECMA-376
  §§17.3.1.1, 17.3.1.37, 17.6.5, 17.8.3.1 and 17.15.3.3; MS-OI29500
  §§2.1.534 and 2.1.556; MS-OE376 §2.1.236; #1177, #1178)
- **docx retained layout:** finalize bookmark metadata only after every page
  story joins the retained graph, and preserve signed table-indent spill while
  exact row height clips only the block axis. (§§17.4.50, 17.4.80 and
  17.13.6.2; #1174, #1175)
- **xlsx interaction:** show overflowing worksheet scrollbars by default, allow
  pointer drag selections to auto-scroll beyond the visible viewport, preserve
  RTL and row/column selection semantics, and bind deferred selection updates to
  the initiating pointer. The multi-window public demo now follows the parent
  light/dark theme. (#1170, #1172, #1173)
- **VS Code packaging:** exclude stale source maps at the VSIX package boundary
  so reused development output cannot unexpectedly double the published
  extension size. (#1171)

## 0.76.1 — 2026-08-07

Patch. Improves Word-compatible legacy layout, stabilizes public-site demos,
and repairs the release workflows without changing the 0.76 public API.

- **docx fidelity:** retain section properties on break-only paragraphs; resolve
  the complete DrawingML style-matrix color choice; preserve absolute VML image
  anchors, CSS declaration precedence, wrap distances, coordinate ownership,
  and signed stacking; render legacy form-checkbox state and sizing; and allow
  authored fixed nested tables to overflow a containing cell when Word does.
  (ECMA-376 §§17.16.29–30, 17.18.87, 19.1.2.19, 20.1.4.1.7 and
  20.1.4.1.30; MS-OE376 §§2.1.505, 2.1.1692, 2.1.1701 and 2.1.1710;
  #1167, #1168)
- **viewer and website stability:** keep the first-page leading padding while
  paginated DOCX/PPTX demos start at scroll position zero, restore homepage
  viewers after browser history navigation, normalize external-link arrows on
  mobile, prevent announcement pages from causing horizontal overflow, and
  document that loading ownership and main/worker execution mode are independent
  choices. (#1164, #1165, #1166)
- **release infrastructure:** isolate VS Code extension package builds from stale
  workspace output and update the GitHub Pages artifact upload action for the
  current runner runtime. (#1162, #1163)

## 0.76.0 — 2026-08-06

Breaking minor release. Unifies Browser Viewer ownership, replaces the legacy
synchronous Node parser helpers with one bounded asynchronous pipeline, and adds
an independently mountable XLSX sheet surface without changing the ordinary
Browser `new Viewer(target)` plus `await viewer.load(source)` flow. See the
[0.75 to 0.76 migration guide](https://ooxml.silurus.dev/announcements/v076-migration-guide/).

- **browser Viewer architecture:** add `XlsxSheetViewer`, a caller-canvas active
  worksheet viewport with selection, search, zoom, logical scrolling, and
  independent sheet navigation. The existing `XlsxViewer` retains its complete
  workbook UI and now composes the same acquisition, geometry, viewport,
  selection, render-dispatch, and surface implementation. DOCX and PPTX single
  and scroll Viewers likewise share the same Canvas lifecycle and static render
  dispatch mechanics without merging their format-specific layout semantics.
  (#1155, #1159)
- **explicit engine reuse:** replace Viewer constructor-option injection with
  synchronous named factories: `fromDocument()`, `fromPresentation()`, and
  `fromWorkbook()`. The normal `viewer.load(source)` path remains the simple,
  Viewer-owned default; factories provide an explicit caller-owned path for
  master/detail, multi-pane, and multi-window rendering. Factory return types
  omit `load()`, conflicting load options are rejected, and borrowed engines are
  never destroyed by their Viewers. A declaration-level symmetry check guards
  these ownership and naming contracts across DOCX, PPTX, and XLSX. (#1160)
- **node parser API:** remove the synchronous `parseDocx()`, `parsePptx()`,
  `parseXlsx()`, `parseXlsxSheet()`, `parseXlsxAllSheets()`, and standalone PPTX
  media extraction compatibility paths. New `materialize*()` helpers preserve
  convenient caller-owned results, while `openDocxDocument()`,
  `openPptxPresentation()`, and `openXlsxWorkbook()` provide bounded sequential
  sessions with cancellation, metrics, archive reuse, deterministic cleanup,
  and runtime recovery through the same canonical acquisition pipeline used by
  Browser rendering. (#1134, #1155)
- **resource governance:** add the shared `resourceLimits.maxArchiveEntries`
  admission policy across Browser main mode, workers, and Node sessions. The
  calibrated default is 4,096 entries, `null` disables only the configurable
  limit, and the non-configurable 20,000-entry structural ceiling remains in
  force. Violations use the existing typed resource-limit error and metrics
  vocabulary. (#1133, #1155)
- **xlsx fidelity and interaction:** localize the built-in short-date format,
  reuse date formatters and streamed worksheet metrics, center wrapped values
  that remain one rendered line, and mirror text overflow, footer controls, and
  sheet-tab ordering/alignment for RTL workbooks. The public site demonstrates
  one parsed workbook rendered as independently scrollable sheets, including
  same-origin popup windows. (#1156, #1157, #1158, #1159)
- **tooling and documentation:** build the libraries with TypeScript 7 while
  isolating the temporary TypeScript 6 Compiler API dependency used by
  declaration tooling. Publish English and Japanese architecture baselines, a
  complete migration guide and site announcement, JavaScript Office Viewer SEO
  metadata, sitemap and robots endpoints, refreshed public API references, and
  updated README screenshots. (#1154, #1155, #1160)

## 0.75.5 — 2026-08-05

Patch. Improves Word-compatible paragraph layout and makes framework examples
usable as both embedded source references and top-level live projects.

- **docx pagination:** carry an explicit `splittable` / `indivisible`
  fragmentation contract from paragraph acquisition through page selection.
  Marker-only and otherwise indivisible paragraphs now paginate atomically,
  while incomplete retained line boundaries fail closed instead of being
  guessed by the renderer. (#1151)
- **docx text:** resolve numbering marker fonts and colours once from numbering
  level and paragraph-mark properties for both body text and text boxes; retain
  the selected font geometry for run highlights; and give positive authored
  character spacing precedence over document-level punctuation compression.
  (§§17.3.2.15, 17.3.2.23, 17.9.24, 17.15.1.18; observed Word inheritance and
  pitch precedence; #1151)
- **website / examples:** present embedded StackBlitz projects as code browsers
  without auto-starting WebContainers, keep top-level links runnable, and use
  the standard shared footer on the framework chooser, framework guides, and
  format pages. (#1150)

## 0.75.4 — 2026-08-04

Patch. Improves Word DrawingML fidelity, safely handles malformed style
inheritance, and adds runnable TypeScript integration guides.

- **docx DrawingML:** preserve inline WordprocessingShape objects through
  parsing, immutable layout, pagination, and paint; retain authored image fills
  through the shared DrawingML fill model; and carry signed run positioning and
  resolved page-field metrics without paint-time inference. (§§20.4.2.7–8,
  20.1.8.14; #1146)
- **docx styles:** detect circular `basedOn` inheritance by style ID and apply
  every unique style once before terminating a malformed revisiting edge. Valid
  paragraph, character, and table style chains remain unbounded by arbitrary
  depth caps, while invalid input can no longer overflow the WASM stack.
  (§17.7.4.3; MS-OI29500 §2.1.233; #1148)
- **website / examples:** publish isolated TypeScript projects and independent,
  search-oriented StackBlitz guides for React, Vue, Svelte, and Solid. The
  public navigation now points to one framework chooser, redundant per-format
  snippets and Storybook links are removed, DOCX teardown guidance uses the
  current `destroy()` lifecycle, and npm discovery includes `office-viewer` and
  `office` keywords. (#1146, #1147)

## 0.75.3 — 2026-08-04

Patch. Restores Word-compatible DOCX pagination at signed `atLeast` spacing
boundaries and keeps scheduled ZIP extraction fuzzing buildable.

- **docx layout:** preserve Word's signed `atLeast` boundary for content-less
  paragraph marks when Far East layout is enabled on an active document grid.
  Negative values retain their authored magnitude, zero follows ordinary
  `atLeast` spacing, and positive values continue to allocate whole grid cells,
  without changing non-grid or `snapToGrid=false` layout. (§§17.3.1.33,
  17.6.5; observed Word behavior; #1144)
- **fuzzing:** align the independent ZIP extraction fuzz target with the
  resource-governed package API, retain the package handle for entry reads, and
  add ordinary CI format and Clippy gates so parser API drift is detected before
  scheduled campaigns. (#1143)

## 0.75.2 — 2026-08-04

Patch. Improves Word-compatible DOCX text metrics, anchored drawing flow,
table pagination, and compound border rendering.

- **docx text:** retain underline decoration across tab advances, preserve CJK
  fallback for fixed-pitch East Asian faces, and resolve Far East layout-grid
  metrics from the East Asia font axis for empty paragraph marks and visible
  Latin or CJK text. (§§17.3.1.37, 17.6.5; observed Word `useFELayout`
  behavior; #1141)
- **docx tables / drawings:** keep overlap-permitted, non-wrapping in-cell
  drawings out of automatic row containment, include winning collapsed-border
  half-rules in non-exact row tracks, and reserve page-local boundary rules
  when selecting split rows. (§§17.4.43, 17.4.66, 17.4.80, 20.4.2.3;
  observed Word row-footprint behavior; #1141)
- **docx borders:** retain compound `ST_Border` rails and paint table outer
  borders as joined closed frames, including continuous corner connections,
  without inferring table structure during the paint pass. (§17.18.2; #1141)

## 0.75.1 — 2026-08-03

Patch. Improves PowerPoint chart and text layout fidelity, keeps spreadsheet
footer navigation stable across zoom levels, and refines the website preview
experience.

- **pptx / charts:** honor authored inner manual plot rectangles instead of
  clamping them to automatic chart gutters, and use PowerPoint's default
  automatic scale target for a deleted value axis whose ticks are not visible.
  This keeps stacked horizontal bars aligned with separately authored labels
  and other slide content. (§21.2.2.89; observed PowerPoint scale behavior;
  #1136, #1138)
- **pptx text:** inherit placeholder text insets from layouts and masters
  attribute by attribute, and exclude a final paragraph's trailing spacing from
  the multi-column overflow decision. This preserves authored page margins,
  wrapping, and column placement. (§21.1.2.1.1; Annex L.3.2.3; #1136)
- **xlsx:** keep the sheet-tab previous/next navigation area at its 100% row
  header width, independently of the worksheet cell zoom. (#1137)
- **website:** retain preloaded home-page viewers across format switches, add
  selectable DOCX/PPTX text layers, keep preview frames and wide content
  responsive, avoid unrelated font downloads during parser prewarming, and
  improve progress feedback and mobile alignment. (#1135) The stacked mobile
  hero icon also retains its full colour in light mode instead of inheriting
  the tablet-layout translucency.

## 0.75.0 — 2026-08-03

Minor. Makes bounded resource use, typed limit failures, and observable usage
part of the public DOCX, XLSX, and PPTX contract while retaining the existing
Viewer construction and `load()` interfaces. It also publishes a redesigned
documentation site and restores two specification-driven DOCX layout cases.

- **core / docx / xlsx / pptx:** add one shared `resourceLimits` policy with
  conservative defaults of 128 MiB for one inflated package part and 256 MiB
  across distinct parts read during a package session. Proven violations reject
  with structured `OoxmlResourceLimitError` details; non-configurable hard
  ceilings continue to guard structural models, caches, renderer indexes, XML
  content, serialization, and decoded images. The former positive
  `maxZipEntryBytes` option remains a deprecated compatibility alias. This also
  incorporates the retained-session budget, poisoning, and actual-inflation
  invariants proposed in #1119. (#1102, #1120, #1130)
- **core / diagnostics:** expose content-free `OoxmlResourceMetrics` through
  `onResourceMetrics` for initial loads and `getResourceMetrics()` for a fresh
  snapshot after lazy work. `debug: true` prints the same measurements as a
  single typography-safe console card; collection does not require debug mode.
  Recognized residual WASM traps remain conservatively classified as
  `parser-crashed`, because panic, allocation failure, stack overflow, and
  explicit `unreachable` can lose their distinct causes at the current WASM
  boundary. (#1102, #1120)
- **xlsx:** stream worksheet XML as acknowledged, complete-row units instead of
  retaining a full-part XML tree. Existing materializing APIs remain compatible
  and are protected by separate model and renderer ceilings. (#1102, #1120)
- **docx / pptx:** stream bounded document units and slides through shared pull
  sessions while preserving DOCX's required sequential pagination and compact
  PPTX bootstrap facts. Raw parts, decoded images, derived images, and slide or
  page caches now have explicit owners and bounded lifecycles. (#1120, #1130)
- **node:** publish uniformly owned `openDocxDocument()`,
  `openXlsxWorkbook()`, and `openPptxPresentation()` sessions with explicit
  `close()` lifecycles, cancellation, resource policy, and metrics. Streaming
  iterators reuse one retained package; canvas rendering continues to require a
  caller-supplied backend. (#1120, #1130)
- **workers:** destroy partially constructed engines after a rejected load, or
  terminate the worker directly when no engine exists, across DOCX, XLSX, and
  PPTX while preserving the original failure. This incorporates and generalizes
  the leak fix proposed in #1124. (#1120, #1130)
- **docx:** measure nested AutoFit tables from intrinsic cell content before
  fitting the parent grid, retain parent-cell coordinates across page slices,
  and account for downward run-position overflow when advancing drop-cap flow.
  (ECMA-376 §§17.18.87, 17.3.1.11, 17.3.2.24; #1129)
- **xlsx:** stop drawing a renderer-owned outside border around the worksheet;
  host applications can frame the target container without a clipped or doubled
  edge around the sheet controls. (#1131)
- **website / docs:** replace the former showcase with a responsive light/dark
  documentation system, migration announcements, complete error-handling and
  deprecation references, clearer API descriptions, production resource
  guidance, and styled inline code. The published Viewer examples and Try Yours
  surfaces retain local-only file processing. (#1131)

## 0.74.6 — 2026-08-01

Patch. Prevents PowerPoint slides from becoming vertically compressed in
continuous-scroll previews after rapid zooming and subsequent scrolling.

- **pptx / vscode:** clear transient preview sizing when recycling a pooled
  slide canvas, so a canvas reused after a pinch or wheel zoom returns to the
  renderer's natural aspect ratio instead of retaining a stale preview height.
  Add regression coverage for zoom-burst recycling and remounting. (#1127)

## 0.74.5 — 2026-07-31

Patch. Restores inherited PowerPoint placeholder geometry and authored text
spacing, enables presentation media in VS Code previews, and improves find and
loading feedback across the viewers.

- **pptx parser:** inherit a placeholder's position and extent from the matching
  layout or master placeholder when the slide-level shape omits its transform,
  while preserving any geometry authored directly on the slide. (#1121)
- **pptx / vscode:** make embedded audio and video interactive in VS Code
  presentation previews, with bounded media lifecycles and graceful handling of
  unsupported or failed media sources. (#1122)
- **pptx / xlsx:** honor explicitly authored DrawingML percentage line spacing
  independently of substituted-font design-height floors. Implicit single
  spacing retains the compatibility floor for tall-metric fonts such as Meiryo,
  while `spcPct` and absolute point spacing follow the document value.
  (§21.1.2.2.5, §21.1.2.2.11; #1123)
- **viewers / vscode:** expose separate CSS colors for ordinary and active find
  matches across DOCX, XLSX, and PPTX. VS Code previews map the colors to
  `ooxmlViewer.findMatchBackground` and
  `ooxmlViewer.findActiveMatchBackground` theme contributions. (#1125)
- **website:** show an accessible progress indicator in Try Yours while a file
  is being parsed and rendered, without replacing the preview surface or
  allowing an older load to overwrite a newer one. (#1125)

## 0.74.4 — 2026-07-31

Patch. Corrects Word measure and table-border semantics, and completes the
continuous-scroll, zoom, selection, and find experience in the website and
VS Code previews.

- **docx parser:** accept absolute-unit members such as `12pt` and `3.6mm` in
  half-point and twips measures, while keeping unsigned font-size and kerning
  values distinct from signed text-position values. Invalid direct values now
  preserve style inheritance instead of collapsing the effective size to zero.
  (§17.18.42, §17.18.81, §22.9.2.14; #1110, #1116)
- **docx:** resolve `nil` and `none` shared-cell borders according to the
  ECMA-376 conflict algorithm, evaluate each segment beside a horizontally or
  vertically merged cell independently, and use the terminal continuation
  cell for a vertical merge's bottom edge. (§17.4.66; #1114)
- **website:** use `DocxScrollViewer` and `PptxScrollViewer` directly in Try
  Yours, retaining selectable text and browser-native find while adding
  trackpad pinch / Ctrl-or-Cmd-wheel zoom. The preview starts at a fixed 90%
  natural scale with a 50% minimum, and PPTX media remains interactive only
  near the real viewport. (#1115)
- **vscode:** preserve a readable natural DOCX scale, fit PPTX slides inside
  the preview width with side gutters, and capture webview trackpad pinch
  gestures. Add a case-insensitive Ctrl+F / Cmd+F popup for DOCX, XLSX, and
  PPTX with next/previous navigation and Escape / close-button dismissal.
  (#1112, #1113, #1117)

## 0.74.3 — 2026-07-30

Patch. Restores equations in VS Code previews and adds consistent continuous
scrolling and zoom controls.

- **vscode:** retain the bundled MathJax and STIX Two Math engine so equations
  render in DOCX, XLSX, and PPTX previews instead of being removed as an
  apparently side-effect-free import. DOCX and PPTX now use their virtualized
  continuous-scroll viewers, while all three formats share zoom-out, current
  percentage, and zoom-in controls. (#1109)

## 0.74.2 — 2026-07-27

Patch. Prevents contextually kerned Japanese closing punctuation from collapsing
onto the following glyph.

- **docx:** constrain document-level punctuation compression by the contextual
  shaped-cluster advance as well as adjacent tight ink. When Canvas has already
  kerned a closing punctuation pair to the retained half-cell, the layout engine
  no longer subtracts the isolated glyph's sidebearing a second time. Paint
  remains measurement-free and consumes the corrected immutable layout.
  (ECMA-376 §17.15.1.18; [MS-OE376] §2.1.562; #1107)

## 0.74.1 — 2026-07-27

Patch. Restores authored rotation for descendants of reflected DrawingML groups.

- **ooxml:** reverse child rotation direction when composing a parent group
  with exactly one reflection, including nested groups and leaf shapes. This
  restores mirrored decorations and other rotated descendants across PPTX,
  DOCX, and XLSX while preserving the shared Annex L transform path.
  (ECMA-376 Part 1 Annex L §L.4.7.4–§L.4.7.6; #1105)

## 0.74.0 — 2026-07-27

Minor. Exposes saved XLSX pivot-table metadata for read-only inspection and
improves authored chart, slicer, and DrawingML fidelity across XLSX and PPTX.
The release also strengthens DOCX punctuation-collision regression coverage and
documents the project's read-only scope.

- **xlsx:** expose immutable saved pivot-table identity, placement, field,
  cache-source, status, and diagnostic facts through
  `Worksheet.pivotTables` / `pivotDiagnostics`. Saved worksheet cells and
  styles remain authoritative; refresh, recalculation, filtering,
  restructuring, and interactivity remain out of scope. Validate package
  relationship facts strictly and report malformed or unsupported cache links
  without trusting suffix-matched relationship types. (ECMA-376 §18.10; #997)
- **xlsx:** resolve custom slicer frame, header, and item-state styles from
  SpreadsheetML table-style DXFs and the Office 2010 slicer-style extension.
  (#1101)
- **charts:** preserve authored series styling, percent-axis display units and
  label sizing, and manual-layout axis-label gutters instead of clipping labels
  to the plot frame. (#1099–#1101)
- **pptx:** render gradient shape strokes and preserve the projected extent of
  DrawingML 3D camera scenes. (#1101)
- **docx:** add an end-to-end paint regression that protects the retained
  layout clearance between compressed closing punctuation and a following
  glyph with left overhang. (#1103)
- **docs:** define the repository as a read-only viewer project and clarify the
  boundary between supported inspection interactions and out-of-scope editing
  or round-tripping. (#1098)

## 0.73.2 — 2026-07-24

Patch. Restores DOCX list-marker, table-pagination, and grouped-drawing geometry
that regressed during the retained-layout migration.

- **docx:** anchor right-to-left numbering markers to the retained aligned line
  instead of the page edge, so bullets and item numbers stay attached to their
  paragraph text.
- **docx:** admit a merged table when its resolved row tracks fit the remaining
  page, avoiding continuation pages that contain only overflowed gauge or bar
  rows.
- **docx:** reproduce Word's observed non-uniform scaling for directly grouped
  leaves at exact odd quarter turns while keeping nested groups and the shared
  DOCX/XLSX/PPTX DrawingML transform on the normative Annex L path. The
  compatibility rule is deliberately scoped to the evidence available in Word.
  (ECMA-376 Part 1 Annex L §L.4.7.4; [MS-OE376] §2.1.1360; #1037, #1096)

## 0.73.1 — 2026-07-24

Patch. Prevents compressed full-width punctuation from colliding with the
following glyph in horizontal DOCX text.

- **docx:** bound document-level full-width punctuation compression by both
  adjacent glyph ink extents. A following glyph that extends left of its
  advance origin can no longer overlap a closing parenthesis or other eligible
  punctuation, including across source-run formatting boundaries. The
  collision constraint is resolved once during layout with a linear grapheme
  pass; paint remains measurement-free and vertical text retains its separate
  geometry path. (§17.15.1.18, §17.18.7; [MS-OE376] §2.1.562; #1094)

## 0.73.0 — 2026-07-24

Minor. Completes the DOCX migration to one immutable layout-to-paint pipeline,
then restores the full fidelity corpus through that architecture rather than
reintroducing renderer-side measurement or legacy fallbacks. The release also
adds bounded partial rendering for unsupported optional drawings, exposes stable
source identities in text-run callbacks, and moves normal type-checking to
TypeScript 7.

**docx — retained layout architecture and fidelity**

- Replace renderer-owned pagination and reduced-state fallback paths with one
  retained, point-space `DocumentLayout`: immutable page/column transitions,
  occurrence-owned paragraphs/tables/drawings, canonical page stories and
  layers, deterministic convergence, and identical main-thread/worker layout
  inputs. Final architecture and compatibility gates now fail closed if an
  alternate layout path is introduced. Public DOCX declarations and worker
  contracts remain compatible. (#1037, #1038–#1077)
- Restore the parser and layout facts needed for Word-compatible pagination and
  paint after the cutover: field/tab boundaries, numbering-indent provenance,
  table/frame/border geometry, text-box and page-owned anchors, inherited shape
  text color, section decorations, East Asian line metrics, and selected-font
  ink. Canvas paint consumes retained geometry without re-measuring it.
  (#1080, #1083, #1084)
- Keep OpenType `vert` acquisition and painting on the same Canvas/font route;
  retain vertical glyph advances and origins; avoid applying negative pitch
  twice to brackets, punctuation, question/exclamation marks, long marks,
  middle dots, and ellipses. Preserve Japanese punctuation/kana compression per
  grapheme through wrapping, continuation, intrinsic measurement, and paint.
  (§17.3.2.10, §17.6.20, §17.15.1.18; #1086, #1091, #1092)
- Reduce repeated retained-layout work through immutable paragraph projection
  caches and dense wrap-polygon memoization. Shared deeply frozen polygons now
  compile once at O(V²) plus O(PV) validation instead of O(PV²), eliminating
  the former O(V³) aggregate case when paragraph acquisitions scale with
  polygon vertices. (#1076)

**docx — failure containment**

- Preserve surrounding document content when an optional VML text path is
  unsupported or an image/chart relationship is unavailable but its authored
  extent is valid. The canonical layout retains a diagnostic no-op node and its
  geometry; invalid numeric geometry and structural failures remain fatal.
  This is a bounded recovery policy, not catch-all exception suppression or a
  legacy renderer fallback. (#1090, #1091; progresses #1088)

**public callbacks and viewer fixes**

- Text-run callbacks now expose stable source identities:
  `DocxTextRunInfo.paragraphId` (`w14:paraId`),
  `PptxTextRunInfo.shapeId` (`cNvPr@id`), and required
  `XlsxTextRunInfo.sheetName` / `cellRef` values. (#1078, #1079)
- XLSX built-in zoom controls explicitly use `type="button"`, preventing them
  from submitting an ancestor HTML form. (#1087)

**tooling and packaging**

- Run project type-checks and declaration emission with the native TypeScript 7
  CLI while isolating TypeScript 6 for tools that still require the legacy
  JavaScript Compiler API. Remove duplicate CI package type-checks, replace
  `vite-plugin-dts` / API Extractor with `rolldown-plugin-dts`, and preserve all
  five published declaration entries and their TypeScript 5.9/6/7 compatibility.
  On the measured Apple Silicon baseline, cold `pnpm typecheck` fell from
  7.41 s to 1.51 s and cold `pnpm build` from 8.47 s to 1.79 s. (#1075)

## 0.72.2 — 2026-07-13

Patch (fixes on v0.72.1). Word-compatible docx layout geometry plus xlsx
cacheless chart and RTL-anchor correctness.

- **docx:** preserve floating-anchor host line metrics independently of the
  drawing payload (picture / chart / shape / group); resolve installed normal
  faces for eligible local metrics while keeping authored styled faces and
  prioritizing embedded regular faces (§17.8.3.3), applied consistently to text,
  floating-anchor hosts, and empty paragraph marks; include justified text and
  picture list markers in paragraph border bounds (§17.9.7, §17.3.1.24); resolve
  each emitted table page slice by the borders it actually paints without
  assuming monotonic row heights (§17.4.66, §17.4.80); honor an explicit
  `atLeast` grid minimum for a tall first line (observed Word behavior). No
  sample-specific thresholds. (#1035)
- **xlsx:** resolve cacheless legacy chart formulas through a shared DrawingML
  resolver contract (category / value / series-name / scatter / bubble sources,
  multi-level categories), with a bounded sparse worksheet-reference session
  shared across charts and sparklines; mirror anchored objects and clipping
  rectangles on right-to-left sheets without flipping content. (#1034)

## 0.72.1 — 2026-07-13

Patch (fix on v0.72.0). Preserves authored OOXML layout and grouped-drawing
geometry that had been discarded or reconstructed from incomplete state before
rendering, which shifted anchored content, lost legacy VML form shapes, and
introduced pagination/border artifacts.

- **docx:** preserve omitted-grid table borders, floating-layout constraints,
  and line metrics consistently across measurement, pagination, and painting;
  implement the legacy VML stroke/fill cascade (default colors, units, dashes,
  endcaps, arrows, geometry) so authored form shapes render (ECMA-376 §17.4.14,
  §17.4.15, §17.4.66, §17.4.85; Part 4 VML §19.1.2.21).
- **DrawingML (docx / xlsx / pptx):** centralize group transforms in the shared
  layer and propagate Annex L scale / rotation / flip semantics consistently
  across all three formats (Annex L §L.4.7.4–L.4.7.6); carry pptx table, chart,
  and media frame transforms through the parser contracts into rendering. No
  document-path or sample-specific thresholds. (#1032)

## 0.72.0 — 2026-07-13

Minor. A large docx fidelity cycle centered on **vertical writing (縦書き)** and
**line-layout correctness**: full tbRl/btLr section support with per-section text
direction, vertical text boxes and vertical ruby, UAX#50 vertical glyph forms
routed through the font's real `vert` glyphs, and Word-adjudicated docGrid /
`contextualSpacing` / table pagination. International text gains dictionary line
breaking for Thai/Lao/Khmer, grapheme-fill breaking for Myanmar/Tibetan, an
extended UAX#14 no-break predicate, and true kashida justification. A per-font
advance model closes the Canvas-vs-Word measurement gap, and the viewers add an
`enableHyperlinks` switch and a shared zoom ladder on the xlsx chrome. ~140 merged
PRs since 0.71.0.

**docx — vertical writing (縦書き, §17.6.20 / §20.1.10.83)**

- **Full vertical-section support.** Section-level `tbRl` and `btLr` now paginate
  and paint through a single vertical path with per-section text direction and
  per-page rotation, mixed vertical + final-horizontal sections, physical-margin
  horizontal headers/footers (§17.10.1), upright block tables with horizontal
  cells (§17.4.80), and physical-page anchor resolution (§20.4.3.x).
- **Vertical text boxes.** `<wps:bodyPr vert>` parses into `ShapeRun.textVert`;
  `vert` / `vert270` / `eaVert` text boxes render with the correct orientation,
  including mongolianVert (column left→right), vertical ruby on the right half,
  upright inline images, and cross-axis autofit grow/shrink for eaVert `spAutoFit`
  boxes (#988, #1000).
- **Real vertical glyphs.** The full Tu/Tr repertoire (brackets, long-vowel ー,
  wave dashes, ：；〖〗) is drawn from the font's OpenType `vert` glyphs when the
  surface can reach the feature, with measure == paint; the earlier manual
  rotate/mirror/shear approximations are dropped where real glyphs exist (#969).

**docx — line layout & pagination fidelity**

- **docGrid cell counting (§17.6.5).** Character-grid line pitch is counted from
  a deterministic design height rather than the substituted font's measured box,
  fixing environment-dependent and scale-unstable page breaks (untabled East
  Asian faces use the Word FE 1.3 × em design height); run character-grid
  participation and the table line-grid compatibility setting are honored.
- **`contextualSpacing` (§17.3.1.9).** Per-side subtraction semantics between
  same-style paragraphs, now also honored inside text boxes.
- **`fitText` (§17.3.2.14).** Parsed as a composite spec and laid out as fit
  regions, with justify/overlay propagation and RTL residual-pad placement.
- **Tables.** Over-tall `vMerge` spans split across pages with per-fragment
  vAlign (§17.4.6/§17.4.85); shared and mid-row page-cut borders resolve as
  §17.4.66 conflicts drawn at the winning cell extent; cell fragments become the
  paint authority for sliced pieces.
- Ruby carries uniform line height into continuations and honors
  `w:rubyPr/w:hpsRaise` (§17.3.3); vanished-mark paragraphs collapse to zero
  height (§17.3.2.41); a trailing empty paragraph grazing the bottom margin is
  kept (#981); numbering markers color from the level and paragraph-mark rPr.

**International text & line breaking**

- **Dictionary line breaking** for Thai/Lao/Khmer, plus breaks at no-space
  SEA ↔ Latin/CJK/digit transitions and mixed CJK+SEA runs (#959, #960).
- **Grapheme-fill breaking** for Myanmar and Tibetan (#961).
- The **UAX#14 no-break pair predicate** is extended beyond LB28 (#966).
- **Kashida justification** via U+0640 tatweel insertion with a Word-parity
  insertion-priority model (§17.18.44, #954, #724); `thaiDistribute` spreads
  across Thai grapheme clusters and Word's SEA justified line fit is matched
  (#991).
- RTL fixes: independent `bCs`/`iCs` complex-script toggles (#937), numbered
  hanging first line at the start indent, and trailing-whitespace placement.

**Fonts & list numbering**

- **Per-font advance model** — condensed-face profiles plus a Canvas-vs-Word
  bias correction, closing measurement drift for present fonts (#794, #698).
- **Cross-font metric emulation reverted** (PR #979 "Regime B"): a missing font
  now falls back to a substitute with natural reflow (page counts may differ from
  the authoring host, by design); the same-font Canvas-vs-Word bias correction
  ("Regime A") is kept.
- `decimalEnclosedCircle` and `aiueo(FullWidth)` list numbering formats.

**pptx**

- Absolute bullet size `buSzPts` (§21.1.2.4.10); bullet sub-properties cascade
  property-wise, including `buClr` on auto-numbered bullets (§21.1.2.4.4).
- UAX#50 vertical glyph orientation in the `eaVert` / stacked paths.
- Duotone applied to picture-fill blips (§20.1.8.23, #889); RTL `tabLst` mirroring
  (#831).

**xlsx**

- UAX#50 vertical glyph orientation in stacked cells; formula vertical-position
  fix (#877); shared image cache across sheets (#781).

**Viewers / interaction**

- **Disable hyperlink interactivity:** every hyperlink-supporting viewer
  (`DocxViewer`, `DocxScrollViewer`, `PptxViewer`, `PptxScrollViewer`,
  `XlsxViewer`) now accepts an `enableHyperlinks?: boolean` constructor option
  (default `true`). When `false`, hyperlink interactivity is disabled entirely:
  no overlay/cell hit-testing, no pointer cursor over links, no default
  navigation (external new-tab / internal bookmark / slide / sheet jump), and
  `onHyperlinkClick` is never called. Links still render exactly as authored but
  are inert. The switch gates the wiring at a single point per viewer rather than
  scattering flag checks through the hit-test/click paths, so the existing
  `onHyperlinkClick` behaviour is unchanged when the option is omitted or `true`.
  (#891, IX1)

- **XlsxViewer built-in +/- zoom buttons now walk the shared zoom ladder:**
  the tab-bar steppers step through the IX9 `ZoomableViewer` presets
  (25 → 33 → 50 → 67 → 75 → 90 → 100 → 110 → 125 → 150 → 175 → 200 → 250 →
  300 → 400 %), exactly like the contract's `zoomIn()`/`zoomOut()`, instead of
  the previous linear ±10 %. Behaviour change for existing users of the
  built-in chrome: from 100 %, "+" still lands on 110 %, but subsequent steps
  now follow the presets (125 %, 150 %, …) and an off-preset wheel-zoomed scale
  snaps onto the ladder on the first step. The slider and `setScale` are
  unchanged. (#842, IX9)

- find / hyperlink / selection overlays track the canvas's actual CSS size for
  responsive layouts.

**Tooling & packaging**

- The markdown package resolves its standalone WASM asset correctly (#730).

## 0.71.0 — 2026-07-06

Minor. The 2026-07 second improvement cycle lands: in-document **find**
(`findText`) and a unified **zoom contract** across all five viewers, clickable
**hyperlinks** with internal-anchor navigation, a rebuilt xlsx number-format
grammar, xlsx **outline grouping** and **furigana**, docx **vertical-text**
(縦書き) fidelity (UAX#50 vertical forms + 縦中横 tate-chu-yoko), docx page
decorations (page borders, line numbers, section vAlign), a large chart
correctness + chartEx pass, WordArt text warps in pptx, and worker-mode parity
for selection / find. New public surface: `findText` / `findNext` / `findPrev`
/ `clearFind`, `getScale` / `setScale` / `fitWidth` / `fitPage`, and
`onHyperlinkClick` on every viewer.

**Viewers / interaction**

- **In-document find:** `findText(query, opts?)` / `findNext()` / `findPrev()`
  / `clearFind()` on `DocxViewer`, `PptxViewer` and `XlsxViewer` — searches the
  whole document, highlights every hit, and tags each match with its natural
  location (docx page / pptx slide / xlsx sheet+cell). Pure string/index math
  lives in `@silurus/ooxml-core`. (#783, IX2)
- **Unified zoom contract:** all five viewers share one zoom API — `getScale()` /
  `setScale(scale)` plus `fitWidth()` / `fitPage()` (fit persists across
  reflow), backed by `core/interaction/zoomable.ts`. Previously zoom was
  inconsistent (single-canvas docx/pptx had no API, scroll viewers only had
  absolute `setScale`, xlsx only had the slider). (#837, IX9 + PD12) The wheel /
  pinch gesture now anchors on the raw pointer, so the point under the cursor
  stays put across all viewers (the padding-scaled horizontal lead-in was
  double-counted). (#882)
- **Clickable hyperlinks + internal navigation:** links in all three formats are
  now clickable via an overlay/hit-test layer (zero canvas repaint — file-specified
  colour/underline are untouched), sanitized through a shared
  `core/interaction/hyperlink.ts`, with an `onHyperlinkClick(target)` callback.
  Internal anchor targets (bookmarks / slide jumps / defined names) resolve and
  navigate. (#775, #778, IX1)
- **Worker-mode selection / find parity:** in `mode: 'worker'`, docx/pptx text
  selection (empty overlay + one-time warn) and `findText` (guard returning `[]`)
  were silently dropped because per-run `onTextRun` geometry could not cross the
  worker boundary. Run geometry now crosses the boundary, so selection and find
  behave identically in main and worker mode. (#841, IX6)

**docx**

- **Vertical text (縦書き) fidelity:** UAX#50 vertical-form substitution provenance
  corrected and dead entries dropped (#789); vertical-text glyphs centred on the
  column by font metrics rather than ink (#792); vertical 、。 kept in the cell's
  upper-right instead of ink-centred low (#793); 縦中横 (tate-chu-yoko) runs
  (e.g. "9月29日") no longer overlap (#834); find/selection overlay over a
  縦中横 run clamped to its one-em cell (§17.3.2.10, #861, #836); pinned by a
  sample-26 regression test. (§17.3.2 vertical text family)
- **International page-number formats (`w:pgNumType` + field switches):** the PAGE
  field honours `<w:pgNumType>` (§17.6.12 restart / format) and `\*` format
  switches — decimal / upperRoman / lowerRoman / upperLetter / lowerLetter native,
  plus per-section restart. (#800, WD2) Extended with hex, numberInDash and
  decimalZero, hebrew2 (appends a ת run, not the repeat-letter scheme), and
  koreanLegal native-Korean numbering; locale-independent switches route through
  core. (§17.18.59 ST_NumberFormat, #860, #795)
- **TIME / DATE fields:** `TIME` / `DATE` fields evaluated against their `\@`
  date-time picture. (§17.16.5.72 / .16, #828)
- **Section decorations:** page borders (`w:pgBorders`, §17.6.10 — standard line
  styles, offsetFrom/display/zOrder defaults; art borders documented as
  unsupported), line numbering (`w:lnNumType`), and section vertical alignment
  (`w:vAlign`) now parse and render — previously ignored. (#807, WD6)
- **Multilevel heading numbering:** a `<w:lvlOverride>` now substitutes the full
  overriding `<w:lvl>` definition (§17.9.7), and `lvl` / `pStyle` numbering-level
  backlinks resolve so a heading chain picks up the right list level rather than
  collapsing to level 0 (§17.9.23 / §17.9.8). (#870)
- **Newspaper-column band geometry:** the multi-column band uses per-section page
  geometry, so a section that changes page size / margins lays its columns out
  against its own page rather than the document's first section. (#865)
- **Hard break opening a paragraph:** a paragraph that BEGINS with a hard
  `<w:br w:type="page"/>` / `column` break used to drop the break together with
  its empty leading chunk, so it never advanced the page/column. The opening
  break is now honoured. (§17.3.1.20, #871)
- **Floating tables — cell isolation + band deferral:** table-cell content is
  isolated from the page's floating objects (a float can no longer reflow text
  inside an unrelated cell), and a page-anchored floating table whose band
  intersects another float table defers a row at a time instead of overlapping.
  (#867)
- **Adjacent cell border conflicts (§17.4.66):** shared internal gridlines were
  double-drawn and neighbour background fills could re-cover already-painted
  borders; conflicts now resolve by border weight (not paint order). (#811, WD7)
- **Table cell theme colour + auto contrast (§17.3.2.6):** runs whose colour is
  never applied route through the auto-contrast pick, and table-cell shading folds
  into the auto text-colour contrast decision. (#848)
- **Table indent (`w:tblInd`, §17.4.50):** parsed and applied. (#827, #819)
- **VML watermark / imagedata (`w:pict`):** bare `<v:imagedata r:id>` inline VML
  images (§19.1.2.11) map to inline image runs; VML text watermarks
  (`v:textpath`, §19.1.2.23) render. (#809, WD3)
- **Run character metrics (`w:w` / `w:spacing` / `w:position` / `w:kern`):**
  the four previously-unparsed run properties parse and apply; `w:w` character
  scale now applies at **paint** under active docGrid / justify so measured and
  painted widths agree (§17.3.2.43, measure == paint). (#813 WD4, #858, #816)
- **Footnotes inside tables:** footnotes referenced from inside table cells are
  drawn at the bottom of the page. (§17.11.10, #849)
- **Paragraph border spacing (§17.3.1.7):** the bottom paragraph-border extent is
  reserved in the vertical flow and mirrored in the cell content measurer. (#847)
- **Textbox default text colour:** `wps:style` `fontRef` honoured as the textbox
  default text colour. (#826, #821)
- **RTL (bidi) tab stops:** tab stops mirror in RTL paragraphs and resolve in
  reading order against the text margin. (#830, #835)
- **RTL floating tables / header images / table width:** column-relative anchors
  resolve against the text column (§20.4.3.4) and the measure pass seeds contentX
  like the paint pass (#844); page/margin-anchored floating tables taller than the
  text region split a row at a time (#845); a floating table's width caps at the
  page, not the text-column band (#852).
- **sample-12 caption pagination:** the 1-inch float line-start rule is scoped to
  CONTENT lines; empty paragraph marks keep the pilcrow threshold (regression from
  #676). (#791)
- **Emphasis mark on fields:** `w:em` wired onto `FieldRun` (PAGE / NUMPAGES). (#758)
- **Blip duotone + alphaModFix on images:** DrawingML `<a:duotone>` recolour
  (§20.1.8.23) and `<a:alphaModFix>` opacity (§20.1.8.6) apply to inline / anchored
  pictures, pinned by a node pixel-probe render test. (#888)

**pptx**

- **WordArt text warps (`a:prstTxWarp`, §20.1.9.19 ST_TextShapeType):** all 40
  presets implemented — Canvas 2D cannot deform glyph outlines, so a per-glyph
  approximation stretches each glyph onto the warp envelope (box-fit semantics).
  (#838, PP4) Single-edge "Follow Path" warps follow the path at natural width
  (followPathUScale, #856, #846); a local envelope-slope shear is applied to each
  warped glyph so the strip edges stay parallel to the envelope (#866); high-curvature
  envelopes subdivide into deviation-driven piecewise-affine strips (#872); and the
  strips draw as clipped vector `fillText` rather than resampled bitmap slices, so
  no seams appear between strips (#876).
- **SmartArt fallback (S → M):** a `<p:graphicFrame>` DrawingML diagram (§21.4)
  with no pre-baked drawing part previously drew nothing; a staged spec-compliant
  fallback (frame → text list) now renders it. (#798, PP3)
- **Table border single-draw:** shared table borders draw once (documented
  span-vs-subdivided-neighbour limitation, #824). (#817)
- **Blip duotone + alphaModFix on pictures:** `<a:duotone>` (§20.1.8.23) and
  `<a:alphaModFix>` (§20.1.8.6) recolour / fade pictures, pinned by a node
  pixel-probe test. (#888)

**xlsx**

- **Number-format grammar rebuild (§18.8.30 / §18.8.31):** the number-format engine
  moves from a regex + `toFixed` approximation to a full tokenizer → AST → renderer.
  New coverage: comma scaling (`#,##0,` = thousands, `0.0,,` = millions), fractions
  (`# ??/??`, Stern-Brocot), conditional sections (`[>…]`), and condition-selected
  negative sections format the magnitude. (#799, XL3)
- **Outline grouping:** Excel row/column outline grouping in both main and worker
  modes — gutter (group bracket + summary elbow), +/− collapse toggle, and numbered
  level buttons. (`<row>` / `<col>` outlineLevel/collapsed/hidden §18.3.1.73 / .13,
  `<sheetPr><outlinePr>`.) Non-shared gutter canvases attach only while an outline
  exists. (#843, hotfix #853, XL4)
- **Furigana (rPh / phoneticPr):** East-Asian furigana implemented — `<rPh sb/eb>`
  (§18.4.6) + `<phoneticPr>` (§18.4.3) parse, drawn only when a cell opts in via
  `ph="1"` (§18.3.1.4). Row-level `<row ph>` toggle inheritance added. (#810 XL5,
  #859, #814)
- **Sparkline implicit references:** `extract_range_values` reconstructs cells that
  omit the optional `@r` attribute (§18.3.1.4 / §18.3.1.73) by tracking row groups
  and a running column, so a sparkline over an r-less worksheet no longer renders
  blank. (#864) Implicit reference fill order documented as convention (not
  spec-mandated). (#851)
- **Shape outline `lnRef idx=0`:** a `<a:lnRef idx="0">` on an xlsx drawing shape is
  treated as "no outline" (§20.1.4.2.19), fixing a stray border around embedded
  equation shapes. (#875)
- **Blip duotone + alphaModFix on pictures:** `<a:duotone>` (§20.1.8.23) and
  `<a:alphaModFix>` (§20.1.8.6) recolour / fade pictures. (#885)

**charts**

- **chartEx renderers (CH15):** funnel / histogram → treemap → sunburst →
  boxWhisker recognised and rendered; chartEx parse centralised in
  `ooxml-common::parse_chartex_part`; boxWhisker outlines stroked in
  accent × lumMod 80%. (#750, #751, #764)
- **3D flatten + stock + auto-title (CH13):** 3D charts flattened, stock charts and
  a synthesized single-series auto-title added. (#753)
- **docx inline charts (CH12):** embedded DrawingML charts render via the shared
  core `renderChart` (new `DocxColorResolver`); line/area data labels honour
  `dLblPos` (default right, §21.2.2.48). (#746, #745)
- **Pie data-label radius:** solid-pie `ctr` data labels placed near the rim
  (§21.2.2.48); series-line `noFill` and per-point `dLbl` overrides honoured. (#808,
  #802)
- **Scatter legend key:** markers-only scatter series draw a **marker** legend key
  instead of a line swatch. (#857, #803)
- **Combo primary value axis:** the primary value axis spans both the bar and line
  series of a combo chart, so a line series no longer rescales the axis on its own. (#874)
- **Gridline z-order + area minor gridlines:** the area renderer now strokes value /
  category major gridlines UNDER the series fills (matching every other cartesian
  renderer and PowerPoint, #881) and honours `<c:minorGridlines>` (§21.2.2.129),
  which it previously ignored (#884).
- **CT_Boolean default audit:** bare chart flag elements honour `val` default=true
  across 10 sites (dml-chart.xsd). (#862, #806)
- **Axis follow-ups:** ST_FixedAngle boundary corrected (open type, closed UI range),
  plus the earlier axis/gridline/title-position work from the cycle. (#786)

**core**

- **Antiqua serif classification:** Antiqua faces classify as serif. (#825, #822)
- **Decimal half-up rounding:** a shared `roundDecimalHalfUp` display formatter
  fixes `toFixed`'s 2.675 → 2.67 problem (Office display rounding). (#863, #801)

**tests / CI**

- **VRT sample matrix:** sample-27..31 added to the VRT matrix with 71 reference
  PNGs (#854); a docx sample-28 page-count regression test pins the hard-break
  pagination fix (#869, #873).

## 0.70.2 — 2026-07-03

Patch (hotfix on v0.70.1). Fixes the packaging of the parser WASM asset
reference, which broke webpack 5 and Next.js consumers in 0.70.x.

- **build:** dist bundles shipped a double-nested
  `new URL(new URL("….wasm", import.meta.url).href, import.meta.url).href`.
  webpack 5 compiled the outer call into an empty critical-dependency
  ContextModule that threw `MODULE_NOT_FOUND` the moment any entry was
  imported, and Turbopack rewrote the outer `import.meta.url` to `file://`,
  breaking the worker's WASM fetch in Next.js (dev and build alike). The
  reference is now emitted as the bare single-level
  `new URL("…", import.meta.url).href`. Verified end-to-end: webpack 5,
  Next.js 16 (Turbopack dev/build), Vite 8 dev/build, plain
  `<script type="module">`. (#715)
- **README:** bundler note rewritten to the verified compatibility matrix —
  Vite 7 dev servers need `optimizeDeps: { exclude: ['@silurus/ooxml'] }`
  (fixed upstream in Vite 8); esbuild / Angular CLI use the `wasmUrl` load
  option. (#715)

## 0.70.1 — 2026-07-03

Patch. Documentation-only: correct the Angular / esbuild guidance for loading
the parser WASM assets (#709). No code changes.

- **README:** the bundler note wrongly claimed esbuild detects the
  `new URL('…', import.meta.url)` asset reference — it does not
  (evanw/esbuild#795), and neither does the Angular CLI's esbuild-based
  application builder (angular/angular-cli#22388). The Angular 19 example now
  documents the verified two-step setup: copy `*_parser_bg.wasm` with an
  `angular.json` assets glob **and** pass `wasmUrl` — the copy alone fixes only
  production builds, because `ng serve` resolves the reference into Vite's
  dep-optimizer cache. Retires the stale `@angular-builders/custom-webpack`
  note. (#710)

## 0.70.0 — 2026-07-03

Minor. Continuous-scroll viewers (`DocxScrollViewer` / `PptxScrollViewer`),
hidden slide / sheet display modes, a docx text-box layout unification, a large
performance pass (parse throughput, wasm chunk size, image-bitmap reuse), and the
math engine reshaped into a lazily-fetched standalone asset. New public surface:
the scroll viewers, `hiddenSlideMode` / `hiddenSheetMode`, and the `wasmUrl` load
option.

**Viewers**

- **Continuous scroll viewers:** `DocxScrollViewer` / `PptxScrollViewer` render
  the whole document as one vertically-scrolling, PDF-reader-style surface. They
  take a container `<div>` (not a canvas), virtualize the page/slide list (only the
  visible window + a small overscan is mounted), recycle canvases, and expose a
  styleable "desk" (`background` / `gap` / `padding*` / `pageShadow`), flicker-free
  Ctrl/⌘ + wheel (and trackpad-pinch) zoom, an optional per-page selectable text
  overlay, and headless-engine injection to share one parse across panes. (#650,
  #651, #652, #653, #654, #655, #656)
- **destroy():** hardened to return the caller-owned canvas to its original DOM
  position and to tolerate stale sibling refs / headless documents. (#659)

**docx**

- **Text boxes on the body engine:** text-box paragraphs now run through the same
  line-layout engine as body text, so kinsoku 行頭/行末禁則 (§17.15.1.58–60), UAX#9
  bidi (`w:bidi`, §17.3.1.6), justification (§17.18.44) and tab stops (§17.3.1.37)
  all apply inside a box. (#697)
- **Floating tables:** split a floating table across pages a row at a time, and
  clamp a page/margin-anchored floating table into its container per Word's
  observed behaviour (§17.4.57). (#691, #694)
- **Text frames:** a page-overflowing text frame keeps with its anchor
  (`w:framePr`, §17.3.1.11). (#690)
- **Float wrap:** a line beside a floating object starts at Word's measured
  one-inch rule rather than a computed offset. (#696)
- **Shrink-to-fit:** draw shrink-fitted lines with the same compression the fit
  judgment assumed, so the measured and painted widths agree. (#703)
- **Paragraph shading / borders:** a paragraph's shading box paints its bottom edge
  by replaying the painted paragraph height (#645-series follow-up, §17.3.1.7).
- **WMF metafiles:** render `META_STRETCHDIBITS` (embedded DIB) via a shared
  `core/image/dib` decoder instead of a black box (#639, cross-package with emf).
- **Layout robustness:** page/line splitting is scale-invariant — the same line
  breaks at any zoom (line rescaling is total over anchored-image segments). (#689)

**pptx**

- **Hidden slides:** `hiddenSlideMode` (`'show'` (default) / `'skip'` / `'dim'`)
  controls how hidden slides (`<p:sld show="0">`, §19.3.1.38) are presented — skip
  keeps absolute indices and honors an explicit goToSlide; dim draws a translucent
  overlay. `setHiddenSlideMode()` / `visibleSlideCount` accompany it. (#637)
- **Callout line ends:** arrow / oval line-end decorations now render on every
  callout series (`ST_LineEndType`, §20.1.8.3), not just callout-1 geometries.
  (#634)
- **Preset engine:** more shapes routed through the shared spec-correct preset
  engine (math operators, matched flowchart shapes, spec-correct micro-geometry —
  the A2 batches). (#687, #695, #704)
- **Parser modularization:** `lib.rs` split into eight focused modules (text,
  shapes, …) with no behaviour change. (#686)

**xlsx**

- **Hidden sheets:** `hiddenSheetMode` (`'show'` (default) / `'skip'` / `'dim'`)
  controls how hidden / very-hidden sheets (`<sheet state>`, §18.2.19) appear in
  the tab bar — skip removes the tab and jumps navigation over it; dim renders it at
  reduced opacity. `setHiddenSheetMode()` accompanies it. (#638)
- **Scroll:** wheel/scroll renders are coalesced onto a single rAF, and stale
  worker bitmaps are dropped with a render-generation counter. (#667)
- **Sheet switching:** parse results and sheet switches cross the worker boundary
  as transferable JSON bytes. (#662, #666, #671)

**perf**

- **pptx parse:** a 15 MB deck parses in ~11 ms (was ~30 ms) — the model is parsed
  once and the worker→main hand-off is a transferable ArrayBuffer decoded a single
  time. (#666, #669)
- **wasm chunks:** the three parser WASM modules ship as real streaming-compiled
  assets (−85–89 % vs the old base64 data-URL inline), with a new `wasmUrl` load
  option to serve them from a CDN or self-hosted path. (#681)
- **math chunk:** the MathJax + STIX Two Math engine (~3 MB) is emitted as a
  standalone sibling asset fetched lazily the first time a document has an equation;
  the opt-in `math.mjs` chunk shrinks from 4.13 MB to a ~1.1 KB loader. (#702)
- **image bitmaps:** a per-document decoded-bitmap LRU cache makes revisiting a
  docx page ~9× faster (no re-decode). (#668)
- **docx cells:** cell-paragraph line layout is stamped at measure and reused at
  paint. (#705)
- **misc:** stateful ZIP archive handles for repeat work, effect hot-path trims,
  and an opt-in `workerTimeoutMs` for wedged-worker detection. (#663, #670, #672)

**internal**

- **Layout contract (B2):** the docx renderer's measure and paint paths are unified
  behind a single line-layout contract, with `line-layout.ts` extracted and the
  compute-once reuse gate hardened. (#684, #693, #700)
- **Shared consolidation:** DrawingML color-node extraction, theme/rels parsing, and
  TypeScript shared types consolidated into `ooxml-common` / `core`. (#677, #680,
  #682)
- **CI:** a rendering smoke test on the browser worker path, and the npm publish is
  gated on tests + publint + attw + a tarball smoke test. (#658, #664)

## 0.69.0 — 2026-06-30

Minor. A CJK text-layout fidelity pass across docx / pptx, plus indent, tab-stop,
and paragraph-border accuracy. No public API changes; the Feature Support table is
unchanged (all affected features were already supported — this release sharpens
their rendering).

**docx**

- **CJK justify / 約物連続:** East Asian runs under a document grid and on
  fully-distributed justified lines are now drawn as one contiguous `fillText`
  with canvas letter-spacing, instead of one isolated draw per glyph. This honours
  the browser's JIS X 4051 約物連続 packing (a closing-class punctuation followed
  by an opening bracket — `：［`, `、［`, `）（` — packs ~half-em), so an opening
  bracket no longer overruns the following glyph (§17.6.5, §17.18.44). (#626, #630)
- **Justify line ends:** a justified (`both`) line terminated by a manual `<w:br/>`
  is left-aligned (a logical line end), while `distribute` still fills it
  (§17.18.44 + §17.3.3.1). A breakable CJK run glued after a Latin word is no longer
  measured as atomic. (#618, #623)
- **Indents:** a numbered paragraph's direct `<w:ind>` overrides the numbering
  level per attribute (§17.9.22); a numbering level's `firstLine` keeps its sign
  (§17.3.1.12); text-box paragraphs honour `<w:ind>` (§17.3.1.12). (#611, #612, #621)
- **Tab stops:** parse `<w:defaultTabStop>` and compute a spec-correct,
  margin-relative tab advance (§17.3.1.37 / §17.15.1.25). (#628)
- **Paragraph borders / shading:** honour a paragraph's *direct* `pPr`
  borders/shading (an `apply_direct_para` drift dropped them); merge borders
  per-edge across the style hierarchy; an explicit nil/none edge clears an
  inherited edge (§17.3.1.7). (#613, #617, #619)
- **Robustness / internals:** cap paragraph paint at the laid-out line count so a
  continuation slice never indexes a phantom line; unify `apply_direct_run` with
  the canonical `apply_run`. (#615, #616)

**pptx**

- **CJK justify / `@spc` / 約物連続:** `@spc` (rPr letter-spacing) justify pieces,
  `@spc` tab-stop segments, and fully-distributed justified runs are drawn
  contiguously with canvas letter-spacing, so 約物連続 opening brackets no longer
  overlap the next glyph (§21.1.2.3.x, §20.1.10.59). (#627, #629, #631)
- **Justify line ends:** a justified (`just`) line ended by a manual `<a:br>` is
  left-aligned, while `dist` / `thaiDist` still fill it (§20.1.10.59 + §21.1.2.2.1). (#624)
- **First-line indent:** unified across the wrap measurement, wrap budget, and the
  draw offset; a positive first-line indent narrows the first line's wrap width;
  list levels inherit `marL` / `marR` / `indent` from the lstStyle cascade
  (§21.1.2.2.7, §21.1.2.4.13). (#614, #622, #625)

**xlsx**

- **Shape text:** honour paragraph indent (`marL` / `marR` / `indent`) on
  shape / text-box paragraphs (§21.1.2.2.7). (#620)

## 0.68.0 — 2026-06-29

Minor. XLSX viewer interactions — drag-to-resize columns/rows, mouse-wheel /
trackpad-pinch zoom, and a customizable selection color — all **view-only**: the
loaded file is never modified. Plus a spec-fidelity and consolidation pass.

- **xlsx (resize):** drag a column or row header border to resize it (`resizable`
  option, default on; set `false` to disable). The dragged size is written into
  the in-memory worksheet model only — it never modifies the loaded file. Column
  widths convert per ECMA-376 §18.3.1.13. (#567, #607, #609)
- **xlsx (zoom):** Ctrl/⌘ + mouse-wheel and trackpad-pinch zoom, in addition to
  the Excel-style slider. The step is exponential in the wheel delta, so the
  total zoom tracks the scroll distance rather than the number of events — a
  trackpad pinch and a mouse wheel covering the same distance zoom by the same
  amount. (#607, #609)
- **xlsx (selection):** customizable cell-selection accent color (`selectionColor`
  option / `setSelectionColor()`; default Google blue, fill at 8% opacity). (#607)
- **xlsx (internals):** the column-width px conversion is now ECMA-376
  §18.3.1.13-exact; the resize hit-test is extracted to a pure, unit-tested
  helper; the local `hexToRgba` is folded into core's shared version (used by
  docx/pptx); and `XlsxViewerOptions` extends the shared core `LoadOptions`
  instead of re-declaring its fields. (#609)

## 0.67.0 — 2026-06-29

Minor. A large DOCX fidelity pass — journal templates (sample-9/12/13) now match
Word across headers/footers, line breaking, justification, and text metrics —
plus cross-format CJK/Latin line-breaking and XLSX rich-text fixes.

- **docx (headers / footers):** headers and footers are now resolved per active
  section per page, including first-page (`w:titlePg`, §17.10.6) and even/odd
  (`w:evenAndOddHeaders`, §17.10.1); a header or footer taller than its page
  margin reserves space so the body never overlaps it (§17.6.11), across every
  column of a multi-column section.
- **docx (line breaking / justification):** a justified (`both` / `distribute`)
  line spreads slack across every inter-CJK boundary including the line's last
  segment (§17.18.44); a CJK run followed by a glued non-starter ("。" / "、" in its
  own run) splits to fill the line instead of being pushed down whole; and a
  UAX#14 LB13 non-starter authored across a run boundary (a leading "," / "。")
  stays glued to its word — fixed consistently in docx, pptx, and xlsx with the
  shared predicate centralized in core.
- **docx (text metrics / layout):** Times New Roman / Arial line height comes from
  the hhea design metrics (matching Word's line box); small caps are sized per
  character so a capital initial stays full size (§17.3.2.33); anchored text-box
  content renders with correct paragraph spacing, style alignment, and z-order; an
  empty paragraph mark reserves a full line; heading numbering shares one counter
  per abstract list (§17.9); a `numId=0` de-listed paragraph drops the inherited
  list indent; a negative `w:pgMar` top/bottom places the body's `|margin|` inside
  the page edge (§17.6.11); and continuous-section spacer paragraphs collapse /
  suppress spacing-before to match Word.
- **docx (columns / figures):** continuous two-column sections balance at line
  granularity; EMF figures crop to their `rclFrame`.
- **xlsx (rich text):** empty shape / cell paragraphs reserve a line; non-wrapped
  rich text honors `\n`; wrapped super/subscript sizes correctly; and a wrapped
  rich cell re-resolves the bidi base direction per LF paragraph.
- **cross-format (core):** `<a:srcRect>` image cropping is unified in core and
  shared by docx, pptx, and xlsx (including the metafile gate via `isMetafileMime`).

## 0.66.3 — 2026-06-24

Patch. DOCX cover-page fix — resolves the 0.66.1 hotfix trade-off (sample-5 and
sample-13 are now both correct).

- **docx (cover page):** sample-5's novel body overprinted the 夢十夜 title page,
  and the 0.66.1 hotfix that fixed it pushed sample-13's intro off the title page.
  The cover is a Word "Cover Pages" building block (ECMA-376 §17.5.2
  `docPartGallery="Cover Pages"`) whose text flow is empty — the page is filled by
  page-anchored cover graphics that don't advance the text cursor — so Word places
  it on its own page via an implicit break. The parser now emits a page break after
  a Cover Pages block, and the section-break reading is restored to the upcoming
  section's start type (§17.6.22). The cover stands alone (sample-5: 7 pages) while
  a `continuous` body after a title section stays on the title page (sample-13: 5
  pages); sample-12 unchanged (3 pages). A redundant cover break adjacent to an
  explicit page/section break is dropped to avoid a spurious blank page.

## 0.66.2 — 2026-06-23

Patch. DOCX RTL / table fidelity fixes.

- **docx (table auto-fit):** an `AutoFit to Contents` table (`tblW=auto`) was sized
  from its saved `<w:tblGrid>` (often the full text column), so it spanned the page
  and overrode its own `w:tblPr/w:jc` placement — sample-7's cover page lost the
  right-aligned and left-aligned tables. `tblW=auto` now sizes from per-cell `tcW`
  /content (ECMA-376 §17.4.63 / §17.18.87); a preferred-width table (`tblW=dxa/pct`)
  still trusts the grid Word baked its layout into (sample-3 unchanged).
- **docx (RTL numbers):** a decimal inside an Arabic run drew reversed
  (`1234.56` → `56.1234`). A single common separator between two numbers now joins
  them into one left-to-right number (UAX#9 W4), so `1234.56` / `1,234.56` / `12:34`
  stay intact while hyphen-separated dates still reorder.
- **docx (RTL text boxes):** a rich (multi-format) text box drew its words in
  logical order, scrambling RTL/mixed text. It now runs the same UAX#9 visual
  reorder (rule L2) body paragraphs use, so RTL words read right-to-left while
  Latin/number islands stay left-to-right (sample-8).

## 0.66.1 — 2026-06-23

Patch. Hotfix for a 0.66.0 regression.

- **docx:** a cover page's `nextPage` section break was read as continuous, so the
  body flowed up and overprinted the title page (sample-5). Use the section
  marker's own break kind again (§17.6.x). A continuous body after a title
  section (sample-13) goes back to the next page until the cover's vAlign
  page-fill is modelled.

## 0.66.0 — 2026-06-23

Minor. A DOCX continuous-section newspaper-column overhaul plus EMF figure
support — dense, multi-page journal templates (sample-12/13) now match Word.

- **docx (multi-column sections):** continuation columns start at the section's
  region top, not the page top (§17.6.4); a section break is governed by the
  upcoming section's start type, so a `nextPage` title section before a
  `continuous` body no longer page-breaks (§17.6.22); header/footer references
  inherit across sections so a running header declared on the first section
  shows on every page (§17.10.1); non-final continuous multi-column sections are
  balanced across their columns, matching Word's page fill (§17.6.4).
- **docx (text & images):** an over-long unbreakable token (e.g. a long URL in a
  narrow column) breaks at the character level instead of bleeding past the
  column (overflow-wrap); consecutive paragraphs with identical `<w:pBdr>` borders
  merge into one box instead of ruling every line (§17.3.1.7); contextualSpacing
  collapses the gap between same-style paragraphs to zero, so a code listing's
  lines sit tight (§17.3.1.9).
- **core (images):** Enhanced Metafile (EMF) parts now rasterize via a new
  [MS-EMF] player (world transform, polylines/polygons, text, DIBs), so EMF
  charts/figures render instead of dropping to blank. (Sub-rectangle cropping of
  metafiles — `<a:srcRect>` — is deferred: the figure is shown in full for now.)

## 0.65.0 — 2026-06-23

Minor. A large PowerPoint chart-fidelity push — blank charts now render, combo
charts gain a secondary value axis, and pie/doughnut colours and labels match
PowerPoint — on top of an extensive DOCX table / floating-layout / list batch
and continued cross-format core unification.

### charts (pptx)

- **Charts that silently rendered as a blank area now render.** Two root causes:
  a relationship `Target` that is a package-root-absolute part name (leading
  `/`, e.g. `/ppt/charts/chart5.xml`; OPC / ECMA-376 Part 2 §9.3) was joined onto
  the source part's directory and the chart graphicFrame was dropped; and a
  `<c:cat>` backed by a `<c:multiLvlStrCache>` (multi-level category axis,
  §21.2.2.114) collapsed every series to a single point — an area chart of one
  point is a zero-width sliver. Both fixed, plus the same absolute-`Target` fix
  for slide parts. (PR #557)
- **Combo charts** (`<c:barChart>` + `<c:lineChart>` in one plot) now plot the
  line series against an independent **secondary value axis** drawn on the right
  — its own nice scale, ticks, labels and rotated title (`axPos="r"` /
  `<c:crosses val="max">`, §21.2.2.33). The auto value-axis major unit is now
  axis-length-aware (a longer axis gets finer gridlines, matching PowerPoint's
  roughly constant gridline spacing), the category baseline draws on top of the
  bars, and value-axis numbers clear the tick marks. (PR #560)
- **Pie / doughnut**: per-slice `<c:dPt>` fill colours render correctly (the
  point index is a child `<c:idx>` element, §21.2.2.84, not an attribute, so
  every slice previously fell back to the series colour), and `<c:showPercent>`
  slice labels (`54% / 27% / …`) now draw. (PR #559, #561)
- Bar / column / area charts gained `<c:majorTickMark>` ruler ticks (default
  `out`, ST_TickMark §21.2.3.48, shared with xlsx); area honours the category
  axis `crossBetween` (half-band inset), draws the value-axis rule, and labels
  every category. (PR #559)

### docx

- **Tables**: cell and column widths size from `<w:tblGrid>` / `<w:tcW>` spec
  geometry via a shared two-pass measure, `tblCellMar` inherits through the
  `TableNormal` style chain (§17.4.41), exact-height row clipping is Y-only so
  nested-table borders survive (§17.4.80), `tblOverlap` is scoped correctly
  (§17.4.56), and border render order / double-border rails and conditional
  (`cnf`) row/column formatting are honoured. (PR #513, #518, #527–#531, #538,
  #542–#547, #549, #553, #555)
- **Floating layout**: page- and margin-anchored floats are pre-scanned so
  earlier paragraphs wrap around them (§20.4.3.x), floating tables, frame
  `vAnchor` banding (§22.9.2.20), drop-cap `framePr`, and image-anchor
  `relativeFrom` / alignment are threaded through (§20.4.3.5 / §20.4.3.2).
  (PR #515, #520, #521, #526, #543, #550, #554)
- **Lists / text**: picture bullets and bullet/inline symbol-font resolution,
  table-of-contents styling (including the in-field hyperlink colour),
  per-section column layout, and sample-10/-11 multi-column + inline-formatting
  fixes. (PR #507, #514, #516, #519, #522, #524, #525, #534, #540)

### core

- Continued cross-format unification: a shared font generic classifier and
  WMF/metafile decoder, symbol-font (Wingdings/Webdings) handling, dash-pattern
  and auto-contrast colour helpers, complex-script code-point segmentation, and
  shared chart axis-line / `crossBetween` helpers. (PR #509–#512, #528,
  #535–#537, #541, #562)

### xlsx

- Merged-cell border z-order and the shared two-pass table-cell sizing path.
  (PR #517, #546)

## 0.64.3 — 2026-06-21

Patch. Crisp 1-px rendering of Excel grid/border lines at devicePixelRatio = 1, header/data alignment, and toned-down homepage copy.

- **xlsx**: Cell borders now render as a crisp single device row at `devicePixelRatio = 1` instead of an anti-aliased ~2-px band. A thin (1-logical-px) stroke drawn on an integer cell edge straddled two device rows at 50% coverage each; an odd-device-width stroke is now nudged half a device pixel onto a pixel midpoint, while even device widths (e.g. a thin border at dpr=2) are left untouched. Border widths stay in logical px — the orchestrator's `ctx.scale(dpr,dpr)` maps them to device px (ECMA-376 §18.18.3 ST_BorderStyle).
- **xlsx**: Row- and column-header separators now land on the exact device pixel of the matching data-grid line (they previously sat one device pixel to the left / above at dpr=1), and the freeze-pane divider lines use a device-correct half-pixel offset (they used a hardcoded logical `+0.5` that blurred at `dpr > 1`). The odd-device-width crisp offset is factored into a shared `crispOffset` helper.
- **site**: Toned down the homepage hero — replaced the "most faithful … on the web" / "pixel-faithful" superlatives with an accurate description and added a brief coverage caveat.

## 0.64.2 — 2026-06-18

Patch. PowerPoint text-rendering fidelity fixes — placeholder alignment now resolves through the slide master, letter spacing counts whole code points, and CJK justification shares the docx code path.

- **pptx**: Placeholder paragraph alignment now inherits through the slide master's `<p:txStyles>` (`titleStyle`/`bodyStyle`/`otherStyle` `@algn`) and matches the layout placeholder by `idx`, so a master-defined alignment is no longer dropped to the `"l"` default nor overridden by an unrelated typeless placeholder's centering. Adds an idx-aware `lookup_alignment` and folds the master `txStyles` alignment into the inheritance chain (ECMA-376 §19.3.1.36 idx matching; §19.3.1.52 → §19.3.1.49/.5/.35). (PR #501)
- **pptx**: Letter spacing (`spc`) is applied per Unicode code point instead of per UTF-16 code unit, so runs containing astral characters (emoji, rare CJK) are spaced correctly. (PR #500)
- **pptx / core**: pptx CJK justification (`just`/`dist`, §20.1.10.59) now runs through the same shared `@silurus/ooxml-core` helper as docx, eliminating the last divergent justify path. (PR #499)
- **site**: The showcase "Try yours" page prewarms the docx/xlsx/pptx WASM engines on an idle tick for a faster first parse, and the homepage browser-tab title now reads "Office Open XML Viewer". (PR #502)

## 0.64.1 — 2026-06-18

Patch. Fixes glyph overlap on justified CJK lines containing punctuation adjacent to Latin text in both docx and pptx.

- **docx / pptx**: `both`/`distribute` (docx §17.18.44) and `just`/`dist` (pptx §20.1.10.59) justification now anchor each sliced CJK piece to the whole-string cumulative advance, preserving the browser's contextual 約物半角 half-width collapse. Previously, summing isolated piece advances overran the segment box and painted the following run on top of the trailing CJK glyph. (PR #497)
- **core**: `justifiedPiecePositions` / `JustifiedPiece` promoted to `@silurus/ooxml-core` so both docx and pptx renderers share the same helper.

## 0.64.0 — 2026-06-17

Minor. Two headline changes plus several rendering features. **(1)** Embedded SVG
images (Microsoft `asvg:svgBlip` extension, MS-ODRAWXML) now render across Word
and Excel as well as PowerPoint, through shared blip helpers in
`@silurus/ooxml-core` and the common Rust crate; PowerPoint additionally renders
pictures that carry *only* the svgBlip (no raster fallback). **(2)** Embedded
images are extracted lazily by zip path instead of being inlined as base64 at
parse time, cutting the parsed-model payload ~90% on image-heavy files. Also:
PowerPoint text highlight, custom-geometry arrow heads, and custom-geometry arc
fixes across all three formats.

### Shared

- **Lazy, byte-on-demand image pipeline.** Parsers now emit each embedded image's
  zip path + MIME instead of a base64 `data:` URL, and the renderers fetch the
  bytes on demand through a `fetchImage(path, mime)` callback (twin of the
  existing audio/video extraction). New size-guarded
  `ooxml_common::zip::extract_zip_entry` plus an `extract_image` WASM export per
  parser. The parsed-model payload drops ~93% (pptx) / ~89% (docx) on
  image-bearing files. Decoded bitmaps and SVGs are cached **per document** —
  keyed by byte source, not by zip path, so two open documents that reuse the
  same internal path (e.g. `ppt/media/image1.png`) never swap images — and are
  released on `destroy()`.
- New `ooxml_common::blip` Rust helpers (`svg_blip_rid`, `blip_embed_rid`,
  `mime_from_ext`) and a shared path-keyed `getCachedSvgImageByPath` decoder in
  `@silurus/ooxml-core`, replacing three divergent `mime_from_ext` copies and the
  previously pptx-only svgBlip logic. `.svg` parts map to `image/svg+xml`
  everywhere; all three renderers prefer the vector original and fall back to the
  raster on decode failure.
- New `highlightBox` core helper: a single source of truth for text-highlight /
  marker extents, shared by the docx and pptx renderers.

### pptx

- Render pictures whose `<a:blip>` carries only the `asvg:svgBlip` extension with
  no raster `r:embed` (e.g. icons inserted as pure SVG) instead of dropping them.
- An SVG picture with an `a:srcRect` crop no longer routes the SVG through
  `createImageBitmap` (which cannot rasterize SVG in every browser); it decodes
  via the shared `<img>` path.
- Honor `a:highlight` (text highlight / marker) on runs (§21.1.2.3.4).
- Draw arrow heads on custom-geometry (freeform / curve) lines, not just preset
  connectors; degenerate arcs are skipped when locating the line endpoints.

### docx

- Honor the `asvg:svgBlip` extension on inline, anchored and grouped pictures:
  draw the vector original, fall back to the raster. `.svg` parts are no longer
  mislabeled `image/png`. (§20.1.8.13 + MS-ODRAWXML SVG extension)
- Custom-geometry `ArcTo` angle fields (`stAng` / `swAng`, §20.1.9.3) now
  deserialize, so arcs in freeform shapes render instead of being dropped.

### xlsx

- Honor the `asvg:svgBlip` extension on `xdr:twoCellAnchor` and grouped pictures;
  `.svg` media parts are no longer excluded from collection.
- Custom-geometry `ArcTo` angle fields (`stAng` / `swAng`) and `ShapeTextRun`
  font fields (`fontFace` / `fontSize`) now serialize as camelCase, fixing
  dropped shape arcs and unstyled shape text.

### node

- `renderSlideNode` accepts an optional `sourceBuffer`; when supplied, headless
  renders extract embedded images for real via `makeSourceBufferFetchImage` (the
  lazy `extract_image` path) instead of skipping them.

## 0.63.0 — 2026-06-17

Minor: Japanese line breaking (kinsoku) and justified-text alignment shared
across PowerPoint, Word and Excel through new `@silurus/ooxml-core` text
kernels; embedded SVG images and more faithful per-slide theme / colour-map
resolution in PowerPoint.

### pptx

- Resolve each slide's theme and master through its own layout→master→theme
  chain and honor the slide-master `<p:clrMap>`, so decks that reuse one master
  across differently-themed slides pick up the right scheme colours. (#471)
- Honor per-slide / per-layout `<p:clrMapOvr><a:overrideClrMapping>`
  (§19.3.1.7), including for colours inherited from the master. (#474)
- Render embedded SVG pictures from the `asvg:svgBlip` Microsoft-2016 blip
  extension as vectors (with the PNG rasterisation as fallback), warming the SVG
  decode cache and cropping against the PNG basis. (#472)
- Recognise embedded video declared via `p14:media` and always draw a paused
  play badge over the poster frame. (#473)
- Justify text alignment (`a:pPr algn="just"` / `"dist"`, §20.1.10.59):
  inter-word slack is distributed across the line and the decoration / text-
  selection layers span the widened gaps; tab runs are guarded. (#481)
- Apply kinsoku in the CJK wrap loop, honoring `a:pPr@eaLnBrk` (§21.1.2.2.7 —
  行頭/行末禁則) via the shared core engine. (#479)

### docx

- Place a list item's first line at `indentLeft` instead of the hanging point,
  and parse `<w:suff>` so the bullet-to-body gap is not hardcoded to a tab. (#476)
- Keep the 字下げ (first-line) indent fixed under justification and apply
  kinsoku across run boundaries when laying out a line. (#477)
- Spread CJK `both` / `distribute` justification by inter-character pitch
  (§17.18.44) rather than only at word gaps, and match the fixed segment exactly
  (not `>=`) so RTL / bidi justified lines no longer drift. (#483)

### xlsx

- Apply kinsoku (行頭/行末禁則) when wrapping CJK text inside a cell, via the
  shared core engine. (#479)

### core

- Hoist the default scheme-slot colour map (dk1/lt1/accent1–6 fallbacks) into
  `ooxml-common` so every parser resolves unmapped scheme slots identically. (#475)
- Extract the kinsoku line-breaking engine into a shared `text/kinsoku` module
  and unify the duplicated CJK break-range predicates into one
  `isCjkBreakChar`, consumed by docx / pptx / xlsx. (#479, #482)
- Extract the justified-line slack kernel (`distributeLineSlack`) into core,
  shared by the docx and pptx justifiers. (#484)

### docs / site

- Add the VS Code Marketplace badge to the README and use Title Case headings;
  surface SVG images and kinsoku in the showcase-site capability columns. (#478)

## 0.62.0 — 2026-06-16

Minor: chart axis titles, borders and value-axis scaling across Excel and
PowerPoint charts; PowerPoint symbol-font runs; plus soft-edge and
embedded-media fixes.

### charts (xlsx + pptx)

- Render chart axis titles at their XML font size / weight / colour, anchored in
  a reserved gutter so they no longer collide with the tick labels, and default
  axis and chart titles to bold (ECMA-376 ST_Style). Extract the scatter
  bottom-axis (X) title, which had been dropped for every scatter chart. (#460, #464)
- Draw a chart-space border when `<c:chartSpace><c:spPr><a:ln>` specifies one,
  and scale axis-line and border widths by `ptToPx`. (#460, #463)
- Extend the value axis to Excel's "nice" maximum (a one major-unit margin above
  the data) and share a single rounding rule for the axis bounds and gridline
  step across bar / line / area / radar / scatter (`valueAxisScale()`). (#465, #467)
- Hoist the chart title / axis-title / border extractors into `ooxml-common`,
  shared by the xlsx and pptx parsers. (#464)

### pptx

- Render `a:sym` symbol-font runs (e.g. Wingdings arrows) instead of tofu. (#462)
- Stop copying large embedded media a second time when building the playback
  handle, so navigating to a slide with a ~200 MB embedded video no longer
  duplicates it on the main thread. (#468)

### core

- Match PowerPoint's soft-edge feather (`softEdge`, §20.1.8.31): build an opaque
  edge-clamped colour layer and replace its alpha with a blurred silhouette
  (σ = rad/3), so the perimeter dissolves symmetrically instead of leaving a
  hard outer step. (#469)

### xlsx

- Scale multi-line cell text line-height and decoration offsets by the cell
  display scale, so they stay proportional at any zoom. (#466)

### site

- Reset the file input so re-selecting the same file on the “try yours” page
  re-renders the preview. (#461)

## 0.61.0 — 2026-06-15

Minor: docx pagination fidelity — floating-object displacement, line-level page
breaks with widow/orphan control, and document-grid line heights — plus shared
arc shape rendering.

### docx

- Account for floating-object vertical displacement in pagination. Body text
  pushed below a full-width anchor-float band (ECMA-376 §20.4.2.x) now consumes
  page space in the paginator exactly as it does in the renderer, so a paragraph
  no longer spills past the bottom margin and is clipped (sample-9 page 4). (#457)
- Split an overflowing paragraph at a line boundary instead of relocating it
  whole, honoring `keepLines` (§17.3.1.14) and `widowControl` (§17.3.1.44 — keep
  ≥2 lines together across a page break). Replaces a `h > ½ page` heuristic that
  suppressed ordinary line-level breaks. (#457)
- Round document-grid line heights up to whole grid cells for East Asian lines
  (§17.6.5 / §17.3.1.32): a CJK line taller than the pitch reserves two cells; a
  Latin line keeps its natural height. Fixes compressed CJK title blocks that
  cascaded every page boundary off Word. (#458)

### shapes (docx + pptx)

- Render the `arc` preset through the shared preset engine so docx and pptx draw
  it identically, and gate connector arrow heads on line geometry. (#455)

## 0.60.2 — 2026-06-15

Patch: docx connector arrow-head correctness.

### docx

- Honor shape `<a:xfrm flipH/flipV>` (§20.1.7.6). docx previously dropped flip
  entirely, so a near-horizontal `straightConnector1` kept the right line but
  swapped its start/end — drawing the arrow head on the wrong tip. Flip is now
  parsed and applied as a canvas transform composed with rotation, mirroring
  the pptx renderer (sample-9 figure 1 leader arrows now match Word).
- Gate connector arrow-head drawing on line/connector geometry instead of any
  preset. `getConnectorAnchors` resolves `path[0]` of any preset, so a filled
  shape carrying an `<a:ln>` head/tail end could otherwise get spurious arrow
  heads at its first subpath's endpoints.

## 0.60.1 — 2026-06-15

Patch: docx shape rendering now goes through the shared spec-driven preset
engine, with connector arrow heads and dash patterns.

### docx

- Route `<a:prstGeom>` shapes through core's `renderPresetShape` engine
  (presets.json, 186 ECMA-376 geometries) instead of the legacy
  `buildShapePath` switch. This recovers 37 preset families that previously
  fell back to a plain rectangle — actionButton (×18), callout2/3 and the
  border/accent callout variants, gear6/9, leftCircularArrow,
  leftRightCircularArrow, leftRightRibbon, lineInv, nonIsoscelesTrapezoid,
  swooshArrow, corner/plaque/squareTabs, flowchartOfflineStorage/Or,
  upDownArrowCallout, chartPlus/Star/X. `arc` keeps its bespoke fallback and
  `custGeom` still uses `buildCustomPath` (PR #450).
- Root cause of the rectangle fallback: core `buildShapePath` matched preset
  names case-sensitively, but docx passed the raw camelCase `presetGeometry`
  — now matched via `toLowerCase()`.
- Connector line ends: parse and render `<a:ln>` `headEnd` / `tailEnd` arrow
  decorations (§20.1.8.3) and `prstDash` dash patterns (§20.1.8.48); the
  shared `drawArrowHead` helper moved from the pptx renderer into
  `@silurus/ooxml-core`.
- Export the `LineEnd` type from the docx public entry point (reachable from
  `DocxDocument` via `ShapeRun.headEnd` / `tailEnd`).

## 0.60.0 — 2026-06-14

Minor: docx floating-object layout (overlap avoidance, below-float line flow)
plus grouped-drawing and shape-fill fixes.

### docx

- Floating-object layout: reposition overlapping floats per `allowOverlap`
  (ECMA-376 §20.4.2.3 mandates it for `allowOverlap="false"`; cross-paragraph
  avoidance for the `"true"` default is Word-parity), flow captions/lines and
  empty / anchor-only paragraph-mark rows (§17.3.1.29) below full-width floats
  (§20.4.2.16/.17), and move a paragraph-anchored float that overflows the page
  bottom to the next page — so side-by-side photos and their captions render
  like Word.
- Shape fidelity: honor an explicit `<a:noFill/>` over the shape style's
  `fillRef` (§20.1.8.44), keep degenerate line connectors (`prstGeom="line"`
  with a zero extent, §20.1.9.18), and compose nested `<wpg:grpSp>` group
  transforms recursively for both shapes and grouped images (§20.1.7.5/.6).
- Emit the paragraph-mark line for anchor-only paragraphs so consecutive
  image-only paragraphs no longer collapse onto each other (fixes shifted
  figure captions).

### xlsx

- Keep merged-cell text rendered when the cell's top-left anchor scrolls out of
  view, by wrapping it in the off-screen-anchor pre-pass.

### docs

- Drop the retired shields.io VS Code Marketplace badges from the README.

## 0.59.3 — 2026-06-14

Patch: shrink the published bundle ~36% by inlining each parser's WASM only once.

- **build**: each parser's WASM was inlined as a base64 data URL twice per format
  — once for the main thread (the canonical `?url` import, posted to the worker)
  and again inside every worker bundle, because the wasm-bindgen glue's
  `new URL('*_bg.wasm', import.meta.url)` fallback was inlined by vite-plugin-wasm
  even though workers always init from the URL the main thread passes. Setting
  `omit-default-module-path` in each parser's wasm-pack metadata regenerates the
  glue without that fallback, so the duplicate copies disappear naturally in the
  build. `dist` drops from 12.69 MB to 8.06 MB; the VS Code extension webview
  shrinks too. No API or behavior change — WASM is still delivered as an inline
  data URL (zero-config), and the glue `init()` is internal (never part of the
  public API; every caller already passes an explicit module).

## 0.59.2 — 2026-06-14

Patch: shrink the VS Code extension bundle.

- **vscode-extension**: the extension renders on the main thread only, but each
  viewer package ships a render worker as a dynamically-imported chunk that
  base64-inlines a second copy of the renderer + WASM. esbuild's `iife` webview
  output cannot code-split that import into a lazy chunk (as the npm build does),
  so it inlined ~2 MB of dead worker code. An esbuild plugin now stubs the
  `render-worker-host` import to a no-op (never reached at runtime here), cutting
  `webview.js` from 10.6 MB to 8.4 MB raw (4.1 MB → 3.2 MB gzip). No behavior
  change — worker rendering was never used in the extension.

## 0.59.1 — 2026-06-14

Patch: fix a first-paint regression introduced in 0.59.0. With `useGoogleFonts: true`,
`load()` force-loaded a fixed set of script-fallback Noto families before first
paint — including all eight CJK families (Noto Sans/Serif KR/SC/TC/JP) requested
with no `text=` subset, i.e. the full multi-MB families — regardless of the
document's content, so a pure-Latin document showed a blank viewer until every
CJK font downloaded. (The 0.59.0 preload fix unmasked this: before it, `.load()`
silently never fired.)

- **fonts**: preload only the Noto families whose script the document's text
  actually contains. A new pure `scriptPreloadNamesForText(text, cjkLang)` scans
  the parsed model's text by Unicode block (early-exit) — Latin-only documents
  preload no script fonts at all; CJK/Arabic/Thai/Hebrew/Devanagari documents
  still preload their faces. The main-thread `load()` and the render worker
  derive the set from the same parsed model, so worker/main rendering stays
  pixel-equivalent.

## 0.59.0 — 2026-06-14

The off-main-thread release: an opt-in `mode: 'worker'` that parses **and**
renders pptx / docx / xlsx entirely inside a Web Worker, returning each frame as
a transferable `ImageBitmap` so document rendering never blocks the UI thread.
Plus a broader script→Noto font-fallback chain under `useGoogleFonts`, and a fix
that makes that web-font preload actually load multi-word families.

core:

- `mode: 'worker'` plumbing shared across all three formats: worker-safe render
  guards (`isHTMLCanvas` / `defaultDpr`), a FontFaceSet-agnostic Google Fonts
  preloader that works off `self.fonts` in a worker, and per-format render
  workers that keep the parsed model worker-side (#427).
- Shared script→Noto fallback definitions — CJK (KR/SC/TC/JP, ordered by the
  document's language), Cyrillic, Thai, Devanagari and Hebrew — appended to the
  canvas font stack under `useGoogleFonts` so non-Latin runs resolve to a real
  web font instead of tofu (#426).
- Fix: `preloadGoogleFonts` loaded nothing for multi-word families. It
  re-selected which faces to load by matching `FontFace.family`, but Chrome
  serializes a multi-word family back with quotes (`"Nunito Sans"`), so the
  match found nothing and the font silently never loaded (worker text then fell
  back to a default face, changing line wrapping). It now loads the FontFace
  objects it created by reference (#436).
- Centralized each format's font-preload name collection so main-thread and
  worker modes always preload an identical set (#428).

pptx / docx / xlsx:

- Headless `mode: 'worker'` with `renderSlideToBitmap` / `renderPageToBitmap` /
  `renderViewportToBitmap` (both modes; worker mode runs off the main thread).
  docx paginates worker-side; xlsx parses sheets on demand in the worker.
  Equations require `mode: 'main'` (#427).
- `mode: 'worker'` on the interactive `PptxViewer` / `DocxViewer` / `XlsxViewer`
  too: the whole viewer — scroll, sheet tabs, frozen panes, zoom, sheet
  switching, media playback — renders off the main thread, painting worker
  bitmaps via a `bitmaprenderer` context. xlsx cell selection still works
  (geometry-based); the pptx/docx text-selection overlay is unavailable in
  worker mode (`onTextRun` can't cross the worker boundary) (#432).
- pptx: worker-mode `presentSlide` composites main-thread video over a
  worker-rendered base; concurrent picture/poster bitmap prefetch shaves the
  serial-await latency off first paint (#427).
- xlsx: anchored images decode via `createImageBitmap` and pattern-fill tiles
  build on `OffscreenCanvas`, so the render path is worker-safe (#427).

docx:

- Honor `m:oMathParaPr/m:jc` for display-math cell layout (§22.1.2.88) (#431).

pptx:

- Don't draw bullet / number markers on empty paragraphs (#425).



The sp3d release: full DrawingML 3-D shape shading — bevels, extrusion side
walls, and a calibrated light rig — layered on the scene3d camera from 0.57.0.
Plus xlsx list data-validation dropdowns, pie/doughnut charts, and an opt-in
Google Fonts toggle in the VS Code preview.

core:

- Bevel shading primitives for `sp3d` (§20.1.5.9 `bevelT` / §20.1.5.5
  `bevelB`): the lip is a distance-field raster whose azimuth is sourced from
  the gradient of a *blurred* distance field (not raw coverage), so the lit
  band is scale-invariant and crack-free at HiDPI — anti-facet passes remove
  the terminator facet on curved silhouettes (#414, #415, #416, #417).
- Bevel band geometry no longer "flat-cuts" elliptical silhouettes; the lip
  width is locked across render scales (#417).
- Light rig (§20.1.5.12 `lightRig`): `rot` reversal + three-point fill light,
  calibrated so matte/plastic materials read correctly (#421).

pptx:

- `sp3d` bevel shading now renders on shapes and pictures — `bevelT` /
  `bevelB` lips lit by `lightRig`, with `matte` / `plastic` materials
  (§20.1.5.9 / .5, #410, #414–#418).
- Extrusion side walls (§20.1.5.3 `extrusionH` / `extrusionClr`) swept under
  the `scene3d` camera, plus `p:sp` scene3d projection so shape text is drawn
  in the projected frame (#410).
- The bevel/scene3d offscreen no longer clips centre-aligned shape borders
  (#420).

xlsx:

- List-type data validation (§18.3.1.32): the selected cell shows a dropdown
  arrow whose click opens a read-only panel listing the allowed values,
  resolved from inline lists or range references
  (`XlsxWorkbook.resolveValidationList`) (#411).
- Charts: pie and doughnut series now render (#396).

vscode:

- Opt-in `ooxmlViewer.useGoogleFonts` setting surfaces the library's
  metric-compatible font substitution in the preview, widening the webview
  CSP to the Google Fonts CDN only while enabled (off by default, and
  force-disabled in untrusted workspaces) (#414).

## 0.57.0 — 2026-06-11

The effects & 3D release: DrawingML shape/picture effects, scene3d camera
perspective, and the shared preset-geometry engine now serving both pptx
and xlsx. Includes two breaking API changes ahead of v1.0 (below).

core:

- Preset-geometry engine (186 presets, ECMA-376 §20.1.9 / §19.5.31.3) moved
  from pptx into `@silurus/ooxml-core` so every format shares it (#392).
- scene3d camera projection: §20.1.5.5/.11 rotation model (left-handed,
  lat/lon/rev), calibrated perspective lens, and a scale-invariant
  supersampled homography warp — mesh error is measured in raster space so
  large / HiDPI renders stay crack-free (#393).
- Canvas effect helpers for inner shadow (§20.1.8.40), soft edge
  (§20.1.8.53) and reflection (§20.1.8.50) (#385).

pptx:

- Shape effects now render: `innerShdw`, `softEdge`, `reflection` (#385);
  the same effectLst applies to pictures (`p:pic`, §19.3.1.37) including
  `outerShdw` and glow (#389).
- Pictures clip to any preset geometry (`prstGeom` as clip silhouette,
  §20.1.9.18) — previously roundRect/custGeom only; the omitted-`avLst`
  default adj is honored (#391, #393).
- 3D camera perspective (`scene3d` camera + `rot`) on pictures, with
  effects applied after projection; `sp3d` contour edge rendered as a flat
  approximation (bevel shading planned) (#393).
- Picture borders: `a:ln` on `p:pic` stroked along the clip silhouette
  (#393).

xlsx:

- Custom table styles (`<tableStyles>`, §18.8.83) no longer synthesize
  borders the file does not define; all seven renderable
  `tableStyleElement` roles are honored (#388).
- Drawing shapes render through the shared preset engine with `avLst`
  adjust handles — parallelograms, callouts, triangles et al. no longer
  fall back to rectangles (#392).
- RTL sheets (`rightToLeft`, §18.3.1.87) keep their top-right start
  position when the host is laid out late or resized (#390).

API (breaking, pre-1.0):

- `XlsxViewerOptions.onSheetChange` is now `(index, total)` matching the
  docx/pptx viewers; read the sheet name via `sheetNames[index]` (#387).
- `PresentationHandle.dispose()` renamed to `destroy()` (#387).
- All types reachable from the public barrels are exported, guarded by a
  compile-time completeness test (#387).

infra:

- CI gates Rust: `cargo fmt --check`, `clippy -D warnings`, and the full
  test suite run on every PR (#386).

## 0.56.0 — 2026-06-11

The right-to-left release: full RTL (Arabic / Hebrew) rendering across all
three formats (issue #366), plus Japanese kinsoku line breaking and Word
table auto-layout.

core:

- From-scratch UAX#9 bidirectional engine behind a swappable `BidiEngine`
  seam — passes the full Unicode conformance suites (BidiCharacterTest
  91,707 + BidiTest 490,852 lines), with a §4.3 HL1 class-override hook
  (#367, #375).
- Google-font preload now awaits every substitute `FontFace` before first
  paint — deterministic rendering across reloads (#375).

docx:

- Right-to-left text: per-line UAX#9 reorder, `w:bidi` / run `w:rtl`
  (ambiguous punctuation → RTL, §17.3.2.30), complex-script formatting axis
  (`w:szCs` / `w:bCs` / `rFonts@cs`, §17.3.2.26/.38/.39 with direct-value
  mirroring per §17.3.2.18), Word-compatible AN digit ordering for dates,
  RTL lists / logical indents (Part 4 §14.11.2), `w:bidiVisual` column
  order (§17.4.1), `w:tcBorders` start/end edges (§17.4.66–67), and theme
  cs-font fallback via `w:themeFontLang` (§17.15.1.88) (#368, #374–#378,
  #380).
- Word table auto-layout: columns sized by preferred widths with a minimum
  content-width floor (`w:tblLayout` autofit, §17.4.52/.63) (#372, #374).
- Japanese kinsoku line breaking (`w:kinsoku` default-on, custom
  `noLineBreaksBefore/After` sets, §17.15.1.58–.60) (#383).
- Line-metric fidelity: substituted fonts use the document font's OS/2 win
  metrics (two-regime floor/shrink), `hRule="exact"` rows clip (§17.4.81),
  zero exact line spacing (#371), and a trailing `<w:br/>` keeps its empty
  line (§17.3.3.1) (#379, #382).

pptx:

- Right-to-left text: intra-line bidi, RTL bullets, `bodyPr@rtlCol` column
  order, `tblPr@rtl` tables, content-driven table row heights (`a:tr@h` as
  minimum, §21.1.3.18) (#369, #375).
- Arabic fallback web fonts are now gated to Arabic-script faces — Latin
  text in substituted fonts resolves sans-serif again (#381).

xlsx:

- Right-to-left sheets (`sheetView rightToLeft`, §18.3.1.87): mirrored
  grid, headers and frozen panes, rich-text cell bidi with `readingOrder`
  (#370, #375).
- Selection overlay and pointer hit-testing share the grid's RTL mirror —
  the selection frame now follows horizontal scrolling (#376).

## 0.55.0 — 2026-06-09

API (all formats) — **breaking, opt-in math only:**

- **The `math` engine is now injected once at construction / load, never
  per-render.** Previously docx took `math` at load while pptx and xlsx took it
  per-render (`renderSlide` / `renderViewport` options) — three subtly different
  shapes for the same dependency. Now it is uniform: pass `math` to a viewer
  constructor (`new DocxViewer/PptxViewer/XlsxViewer(target, { math })`) or to a
  headless `.load()` (`DocxDocument` / `PptxPresentation` / `XlsxWorkbook`), and
  every render reuses it. `math` is a dependency injected once, mirroring the
  viewer ↔ headless symmetry, and render methods now carry only layout options.
- **Breaking:** `RenderSlideOptions.math` (pptx) and `RenderViewportOptions.math`
  (xlsx) were removed; `math` was added to the shared `LoadOptions` and removed
  from the shared `RenderOptions`. Code that passed `math` to `renderSlide` /
  `renderViewport` must move it to the viewer constructor or `.load()`. Callers
  that already inject via the viewer/headless constructor (the documented path)
  are unaffected. docx behaviour is unchanged. The opt-in tree-shaking guarantee
  is unchanged: omit `math` and the ~3 MB engine never enters the bundle.
- The VS Code extension now also renders equations in **xlsx** (it already did
  for docx/pptx); the showcase site's "try" page injects `math` at load.

## 0.54.0 — 2026-06-09

xlsx:

- **A custom `numFmt` with `formatCode="General"` now renders the cell value
  instead of the literal text "General".** LibreOffice Calc writes a custom
  numFmt (id ≥ 164) with `formatCode="General"` for every workbook it saves; the
  formatter only reached the General path via the builtin `numFmtId=0`, so these
  cells tokenised "General" as a literal pattern and every numeric cell showed the
  word "General". ECMA-376 §18.8.30 reserves "General" as the General number
  format regardless of `numFmtId`, so a trimmed, case-insensitive
  `formatCode === "general"` is now normalised to it (#358).

charts:

- **Chart axis ticks and data labels with an explicit `formatCode="General"` now
  render the value.** `formatChartValWithCode` only fell back to the General
  formatter for null/empty codes, so the `<c:numFmt formatCode="General">` that
  LibreOffice emits on axes and data labels was tokenised as a literal pattern.
  Shared by pptx/docx/xlsx charts via `@silurus/ooxml-core` (#358).

docs:

- The README "Demo (Storybook)" link is relabelled "Live demo" — it points to the
  project site (`ooxml.silurus.dev`), not Storybook — and the headless-engine
  `Examples` reference now links to `/storybook/`, where those stories live.

## 0.53.0 — 2026-06-09

pptx:

- **Table styles now apply cell fill, text colour and bold from `tcStyle` /
  `tcTxStyle`.** The cell fill is wrapped in `<a:fill>` (ECMA-376 §20.1.4.2.27),
  which the parser skipped, so `wholeTbl` / `firstRow` / banding fills never
  resolved (transparent cells); and `<a:tcTxStyle>` (per-role default colour and
  `b="on"` bold) was ignored, so header text rendered black/non-bold. Table
  `<a:tint>` now uses the literal ECMA-376 §20.1.2.3.34 formula (a 20% band is a
  near-white wash) instead of the SmartArt linear lerp. Built-in "Medium Style 1
  - Accent 2" tables now match PowerPoint (orange header + white bold text,
  light-pink banding).
- **List bullets are inherited from the layout / master `lstStyle`.** Paragraphs
  with no explicit `<a:buChar>`/`<a:buAutoNum>` now resolve their marker from the
  per-level bullet cascade (master `bodyStyle`, layout placeholder lstStyles) by
  `lvl` (§19.7.10 / §21.1.2.4), with the matching hanging-indent metrics — body
  placeholders that previously rendered with no bullets now show the master `•`
  or a layout auto-number.
- **Line arrowheads enlarged to match PowerPoint.** The sm/med/lg width/length
  multipliers were ~half PowerPoint's size (§20.1.10.32/.33 define the steps only
  as relative); a lg/lg triangle now measures ≈8× line width, matching the PDF.
- **Stale slide renders are cancelled to stop canvas ghosting.** `renderSlide`
  is async (it awaits image/equation decode), so navigating faster than a render
  completes interleaved multiple slides onto one canvas. A per-canvas render
  token now makes superseded renders bail, so the latest slide always wins.

## 0.52.0 — 2026-06-09

pptx:

- **Placeholder body text now inherits the master `txStyles` colour even when
  bound by `idx`.** A slide body placeholder bound by `idx` (e.g.
  `<p:ph idx="35"/>`) whose matching layout shape declared size-but-not-colour
  rendered black instead of the master `bodyStyle` colour. Colour resolution was
  idx-strict and returned early on a missing layout-idx colour, never falling
  through to the master default. The idx-strict rule (ECMA-376 §19.7.16) only
  applies to the layout tier — it stops a sibling layout placeholder from leaking
  its colour. The master `txStyles` tier (titleStyle/bodyStyle/otherStyle) is a
  document-wide default keyed by placeholder *type* (§21.1.2.4 / §19.3.1) and is
  inherited regardless of `idx`. Fixes white-on-dark body text (master
  `schemeClr bg1`) rendering black on themed decks.

## 0.51.0 — 2026-06-09

xlsx:

- **OMML equations now render in shapes / text boxes (opt-in).** Excel stores
  "Insert > Equation" as OMML inside the shared DrawingML `<xdr:txBody>` grammar
  (ECMA-376 §22.1), exactly like PowerPoint. The xlsx renderer now parses those
  `m:oMath` / `m:oMathPara` runs and renders them through the same `MathRenderer`
  DI used by docx/pptx — pass `math` (from `@silurus/ooxml/math`) to `XlsxViewer`
  (or via `XlsxWorkbook.renderViewport` opts); omit it and the ~3 MB engine is
  tree-shaken away and equations are skipped. `ShapeTextRun` became a tagged union
  (`text` / `break` / `math`) mirroring the pptx text-run model.
- Equations are parsed in `oneCellAnchor` shapes and in shapes wrapped in
  `mc:AlternateContent` / `a14:m`, not just `twoCellAnchor` (parser `drawing.rs`).
- Fixed shape colour resolution for equation boxes: `<a:solidFill>` now applies
  DrawingML transforms (`lumMod` / `lumOff` / `shade` / `tint` / `satMod`) and
  resolves `<a:sysClr lastClr>`; an `<a:ln>` with a fill but no `w` defaults to
  0.75 pt; equation glyph colour reads the math run (`m:r`) and ignores the
  structural `<m:ctrlPr>` fill.
- Shape text and equations now scale with `cellScale` (the Excel zoom slider),
  matching how cell text scales — previously the shape box grew with zoom while
  its contents stayed a fixed pixel size and drifted out of alignment.

VS Code extension / docs:

- Fixed the VS Code Marketplace homepage link (now points to the project homepage)
  and ran a documentation-staleness audit (PR #352).

## 0.50.1 — 2026-06-04

VS Code extension:

- **Equations now render in the webview.** Two causes: since 0.49.0 the math
  engine is opt-in (the webview wasn't passing a `math` engine), and the
  engine's lazy `<script>` injection is blocked by the webview's nonce CSP. The
  extension now bundles the self-contained MathJax + STIX Two Math engine into
  the webview (sets `globalThis.__ooxmlStix2` on load — no script injection,
  CSP-safe) and passes a `MathRenderer` adapter to the docx/pptx viewers.

(No functional change to the npm library; version bumped to keep the single
release series.)

## 0.50.0 — 2026-06-04

docx:

- **Tables split across pages.** A table taller than the page was paginated as
  one atomic block and clipped at the bottom margin; it now splits row by row
  (ECMA-376 table pagination). Breaks land only on vMerge-safe boundaries
  (§17.4.85) and leading `w:tblHeader` rows (§17.4.78) repeat at the top of each
  continuation page.
- **Inline math reserves a full line box.** A math run's line height was taken
  from the MathJax SVG ink extents, so a short equation (a lone "−", a single
  operator) collapsed its line — and its table row — to near-zero and pinned the
  glyph to the top of the cell. The line box is now floored to the run font's
  natural ascent/descent (tall math keeps its larger ink box).

xlsx:

- Activating a sheet tab no longer scrolls the page. `XlsxViewer` kept the
  active tab visible with `scrollIntoView`, which also scrolled every ancestor
  (including the document); it now scrolls the tab strip horizontally only.

Docs site:

- "Try yours" renders pptx with interactive audio/video playback (only on-screen
  slides hold a live handle). Its slides render at display width so the media
  controls aren't shrunk. The per-format hero copy no longer references the
  cryptic "sample-1.xlsx".

## 0.49.0 — 2026-06-04

Packaging: **the math engine is now opt-in.** ⚠️ Breaking change.

- The MathJax + STIX Two Math engine (~3 MB) was statically imported by the
  docx/pptx renderers, so every consumer shipped it in their initial bundle even
  with no equations. It now lives behind a separate entry point,
  `@silurus/ooxml/math`, exposing a named `math` engine. Pass it to a viewer to
  render equations; omit it and a bundler tree-shakes the ~3 MB away entirely.

  ```ts
  import { DocxViewer } from '@silurus/ooxml/docx';
  import { math } from '@silurus/ooxml/math';
  new DocxViewer(canvas, { math });
  ```

  Works for `PptxViewer` and the headless `DocxDocument` / `PptxPresentation`
  APIs (all take `math` in their options). xlsx never references the engine.
- **Migration**: equations in docx/pptx no longer render automatically — add the
  `@silurus/ooxml/math` import and pass `math`. No change needed if you don't use
  equations (and you no longer pay the ~3 MB for them).
- Docs site: the "Try yours" page enables equation rendering; the pptx
  master-detail demo's large preview now fills its pane.
- Repo hygiene: internal design/plan/dev-note docs (`docs/superpowers/`,
  `docs/dev-notes/`) are no longer tracked.

## 0.48.1 — 2026-06-04

Docs: correct the README "Bundle size note" — the package became ESM-only in
0.47.0, so the note no longer describes a CJS output or "single module format"
tree-shaking; it now reflects the ESM-only bundle and the shared, lazily-loaded
math engine.

## 0.48.0 — 2026-06-04

Packaging: **smaller math engine.**

- The bundled STIX Two Math font now ships only the math-relevant glyph ranges;
  non-math ranges (Cyrillic, phonetics, dingbats, accented-Latin variants) are
  omitted. Math italic variables, Greek, blackboard-bold, script, fraktur,
  sans-serif/monospace variants, operators, arrows, accents and stretchy
  delimiters are all retained. Engine asset 4.2 MB → 3.0 MB; package unpacked
  11.3 MB → 9.6 MB, tarball 4.3 MB → 3.7 MB.
- Edge case: an equation using a non-Latin/non-math alphabet (e.g. a Cyrillic
  variable) would now show a missing glyph; such usage is vanishingly rare in
  OOXML math.

## 0.47.0 — 2026-06-04

Packaging: **ESM-only distribution.**

- The published `@silurus/ooxml` bundle inlines a large math-typesetting engine;
  emitting a duplicate CommonJS copy of every chunk roughly doubled the package.
  We now ship **`.mjs` only** (no `.cjs`), halving the package: unpacked
  22.3 MB → 11.3 MB, tarball 8.4 MB → 4.3 MB.
- **Breaking** for `require('@silurus/ooxml/…')` (CommonJS) consumers — use an
  `import` instead. Every modern bundler (Vite / webpack / Rollup / esbuild /
  Next) and Node ≥ 20 consume ESM, and the documented examples already use
  `import`.

## 0.46.0 — 2026-06-04

PowerPoint equation rendering, and a new shared math font.

### pptx

- **OMML equations** (ECMA-376 §22.1) now render in PptxViewer — inline and
  display math, including PowerPoint's `a14:m` / `mc:AlternateContent`
  wrappers and bare `a14:m`. Fractions, n-ary operators, radicals, matrices,
  accents/overbars, norms, sub/superscripts, scripts, blackboard-bold, etc.
- Equations inherit their run colour (e.g. a purple title) and font size.
- **Font fidelity**: pptx now loads the metric-compatible Office substitutes
  (Calibri → Carlito, Cambria → Caladea) like docx/xlsx, so text matches
  PowerPoint's advance widths and no longer overflows `wrap="none"` boxes.
- **Shapes**: a wedge callout whose tail tip is dragged inside the body now
  renders as the plain (rounded) base shape — no spurious inward notch.

### core

- **Math engine** moved to MathJax v4 with the **STIX Two Math** font baked in
  statically — a Times-like face close to PowerPoint's Cambria Math. Fully
  offline (DOM-free, zero network, zero cross-origin); works out of the box on
  `npm install`. The OMML parser is hoisted into the shared `ooxml-common`
  crate and reused by docx and pptx.

### build

- Viewer packages no longer copy sample fixtures into `dist/`, and the math
  engine is tree-shaken out of viewers that don't render equations (xlsx).

## 0.45.1 — 2026-06-04

Patch fixes for docx math (OMML) rendering.

### docx

- **Cases / piecewise**: a delimiter with an explicit empty closing char
  (`m:d` `begChr="{"`, `endChr=""`) no longer renders a spurious right
  parenthesis — an empty delimiter char now produces an invisible fence rather
  than falling back to `)`.
- **Group-char arrows**: `m:groupChr` arrows (`\to\above` / `\to\below`) render
  at a fixed accent size instead of being stretched to a narrow base (which
  looked cramped / clipped). Only brace-like group chars (overbrace / underbrace)
  stretch.

## 0.45.0 — 2026-06-04

A consistency pass over the public API ahead of a future 1.0, plus a
concurrency bug fix in the parser workers. **This release contains breaking
API changes** (renamed types and a changed `XlsxWorkbook` construction path);
see "Breaking changes" below.

### Fixed

- **Worker response correlation (pptx / docx / xlsx)**: the docx and xlsx
  parse clients matched worker responses by message `type` only, so with two
  requests in flight (a thumbnail grid, concurrent `parseSheet` calls) the
  first response of a matching type could resolve the wrong promise, and an
  unrelated message left a promise pending forever. All three packages now
  correlate by a per-request id via a shared `WorkerBridge` in
  `@silurus/ooxml-core` (covered by unit tests). pptx was already correct.
- **`DocxViewer` worker leak**: `DocxViewer` had no teardown path, leaking its
  parser worker and injected DOM wrapper. It now exposes `destroy()`.

### Breaking changes

- **`XlsxWorkbook` construction** now matches `PptxPresentation` /
  `DocxDocument`: use `await XlsxWorkbook.load(source, opts)` instead of
  `new XlsxWorkbook()` followed by `wb.load(source)`.
- **Public type renames** to remove cross-package name collisions and a DOM
  global shadow:
  - docx data model `Document` → `DocxDocumentModel`
  - docx `TextRun` → `DocxTextRun`
  - xlsx `Fill` → `CellFill`, `Font` → `CellFont`
  - the text-overlay callback payload `TextRunInfo` → `PptxTextRunInfo` /
    `XlsxTextRunInfo` (docx was already `DocxTextRunInfo`)
  - the four per-package `LoadOptions` are now a single shared type re-exported
    from each package (`maxZipEntryBytes` moved into the core `LoadOptions`).

### Added

- `DocxViewer`: `onError` / `onPageChange` callbacks and a `canvasElement`
  accessor. `XlsxViewer`: `goToSheet` / `nextSheet` / `prevSheet`,
  `sheetIndex` / `sheetCount`, and a `canvasElement` accessor — navigation and
  accessors now parallel `PptxViewer`.
- Unified `load()` error contract across all three viewers: if an `onError`
  callback is set it is invoked and `load` resolves; otherwise the error is
  rethrown (no more silent swallowing).

### Internal

- New `@silurus/ooxml-core` building blocks: `WorkerBridge` (+ `decodeDataUrl`)
  for worker request/response correlation, and `units.ts` centralizing the
  pt→px and EMU constants (`PT_TO_PX`, `EMU_PER_PT`, `EMU_PER_PX`,
  `EMU_PER_INCH`) that were previously re-spelled four different ways.
- xlsx VRT references regenerated from the current render (xlsx has no
  Excel-export ground truth, so the renderer is its own baseline).

## 0.44.0 — 2026-06-04

Adds OOXML math (OMML) rendering to the docx viewer via bundled MathJax, plus
table-style fidelity (shading / banding / borders / alignment) and table-of-
contents rendering (dot leaders, right-aligned page numbers). Verified against
the Word PDF export of the test document.

### docx

- **Math equations (OMML)**: `m:oMath` / `m:oMathPara` are extracted in the Rust
  parser into a shared AST (fractions, sub/superscripts, n-ary with correct
  limit placement, radicals, delimiters, matrices / `eqArr`, `limLow` / `limUpp`,
  group chars, bars, accents) and rendered via **MathJax** — converted to MathML,
  then SVG, then rasterized onto the canvas. MathJax (Apache-2.0) is **bundled and
  loaded same-origin** (no cross-origin request); `setMathJaxUrl` overrides the
  source. Equations size to the surrounding text and center as display math.
- **Table styles**: resolve `w:style type="table"` cell shading, borders, and
  conditional formatting (`tblStylePr` firstRow / band1Horz / band2Horz),
  honoring each row's `w:cnfStyle` bitmask (§17.4.7) — so banded tables paint
  correctly. Table `w:jc` centering and display-equation cell centering added.
- **Table of contents**: tab **leaders** (dot / hyphen / underscore, §17.3.1.37)
  and **right / center / decimal tab stops** (measured from the text margin), so
  TOC entries render `heading … page` on one line with flush right-aligned page
  numbers. Complex multi-paragraph fields (TOC) now render their result content
  (only PAGE / NUMPAGES are recomputed), fixing a dropped first entry.
- Internal-document links (TOC entries, cross-references) render as plain body
  text instead of the Hyperlink style's blue / underline, matching Word; external
  URL links stay blue + underlined.

## 0.43.0 — 2026-06-03

Adds Excel-style sheet-tab colors and a zoom slider to the xlsx viewer, plus a
PowerPoint chart-axis fidelity fix verified against the PDF exports of the test
decks.

### xlsx

- **Sheet tab colors**: `<sheetPr><tabColor>` (ECMA-376 §18.3.1.93; theme +
  tint / indexed / rgb) now renders as a color bar along each sheet tab's bottom
  edge. The color is surfaced on the workbook sheet list via a bounded
  worksheet-head read (`<sheetPr>` is the first child, so `<sheetData>` is never
  inflated), so every tab paints up front without eagerly parsing each sheet
  (#315).
- **Zoom slider**: an Excel-style zoom control pinned to the right end of the
  sheet-tab bar (10%–400%, with 100% at the slider's center via a
  piecewise-linear position→scale map). Gated by the new `showZoomSlider`
  viewer option (default on); `zoomMin` / `zoomMax` are configurable (#315).

### pptx

- **Chart axes**: horizontal bar charts now draw the category-axis line
  PowerPoint renders. The left rule was previously misattributed to the value
  axis — in a bar chart the category axis is the vertical/left one — so a chart
  whose value axis is `<c:delete val="1">` (sample-2 slide-16) drew no axis line
  at all. Axis tick labels now honor the file's `<c:txPr>` text color and
  `<c:spPr><a:ln>` line color (ECMA-376 §21.2.2.*) instead of a hardcoded gray,
  resolved through the lumMod/lumOff path (tx1 15%/85% → ~#D9D9D9, bg1 75% →
  #BFBFBF); this also fixes slide-7's column charts (#314).

## 0.42.0 — 2026-06-03

Rendering-fidelity release, verified against the Word / PowerPoint / Excel PDF
exports of the test decks. Continues replacing sample-fit heuristics with
spec-faithful behavior and expands the canvas-free unit-test coverage.

### Rendering fidelity

- **pptx**: SmartArt shapes now honor the explicit text frame PowerPoint stores
  per shape in the fallback drawing (`<dsp:txXfrm>`), so labels land where
  PowerPoint puts them — e.g. a process arrow's bullet list starts past the
  overlapping circle node instead of behind it, and a roundRect label clears the
  badge rect overlapping its bottom (#312). Preset-geometry text also lays out
  inside the geometry's text rectangle before insets apply (ECMA-376 §20.1.9.21),
  fixing centered arrow text drifting into the arrowhead and roundRect corner
  insets.
- **pptx**: per-list-level default font sizes (`lvl1pPr`..`lvl9pPr` `defRPr sz`,
  §21.1.2.4) are inherited from the slide master / layout, so a 2nd-level bullet
  shrinks (28→20pt) as in PowerPoint instead of staying at the level-1 size (#311).
- **pptx**: media playback time renders with tabular figures (each digit in a
  fixed slot), removing the layout jitter as the clock ticks (#310).
- **docx**: `auto` / single line spacing is sized from the intended font's
  Windows metrics (§17.3.1.33), fixing vertical drift where overlapping title
  lines accumulated down the page (#306).
- **docx**: an explicit `<w:color w:val="auto"/>` is honored as the automatic
  (black) color and overrides an inherited style color (§17.3.2.6), so
  `auto`-colored runs under a gray character style render black, not gray (#307).
- **docx**: per-cell `<w:tcMar>` margins override the table-level `<w:tblCellMar>`
  default (§17.4.42 over §17.4.41), and empty paragraphs contribute their font
  metrics — restoring missing space before cell content (#309).
- **xlsx**: per-series chart data-label colors (`<c:ser><c:dLbls><c:txPr>`,
  §21.2.2.216) are resolved individually instead of collapsing every series to
  the first series' color — parity with the pptx chart fix (#308).
- **xlsx**: a number format with a dedicated negative section formats the value's
  magnitude in it (§18.8.30), so `0;(0)` renders -5 as `(5)`, not `(-5)` (#301).

### Charts

- The automatic value-axis maximum restores Excel's documented headroom — the
  first major unit above `Ymax + (Ymax - Ymin)/20` — so the tallest series sits
  below the top gridline rather than flush, fixing auto-scaled bars that had
  become ~10% too tall (#304).
- Stacked bar-chart data labels render with the correct per-series color, comma
  grouping, and visibility vs PowerPoint (§21.2.2.216) (#305).

### Internals

- Axis-scaling math (`niceStep` / `niceAxisMax` / `niceAxisMin`) is extracted to
  a canvas-free `axis-scale.ts` module with unit tests locking the Excel-faithful
  auto-max behavior (#302).
- Added vitest unit tests for the xlsx formula engine and number formats
  (ABS/INT/MOD/CEILING/FLOOR, ISBLANK/EXACT, COUNTIF, DATE, date format codes)
  (#301, #302).

## 0.41.0 — 2026-06-01

Rendering-fidelity and performance release. Replaces several sample-fit
heuristics with spec-faithful behavior (verified against the Word / PowerPoint
PDF exports of the test decks), and removes per-frame work from the hot render
paths. Also lands the engineering foundation for a stable release: VRT
regression detection, a modular xlsx parser/renderer, and PR-gating CI.

### Rendering fidelity

- **pptx**: titles and captions now honor `cap="all"` / `cap="small"` inherited
  from the slide master/layout placeholder style (ECMA-376 §21.1.2.3.13), not
  just from the run — e.g. a template `titleStyle` with `cap="all"` upper-cases
  mixed-case text exactly as PowerPoint does.
- **pptx**: normAutofit now applies PowerPoint's stored `fontScale` /
  `lnSpcReduction` (§21.1.2.1.3) instead of re-deriving the shrink with a search,
  reproducing PowerPoint's exact text layout.
- **xlsx**: cell indentation is `indent × 3 × MDW` of the normal-style font
  (§18.8.1), replacing an ungrounded font-size factor.
- **charts**: the automatic value-axis maximum is the smallest major-unit
  multiple ≥ the data max — no extra "headroom" step — matching Excel; overlap
  is handled by honoring `<c:plotArea><c:manualLayout>` (§21.2.2.32), which the
  waterfall renderer now respects too.
- **docx**: `<w:lastRenderedPageBreak/>` (Word's layout cache, §17.3.1.20) is
  ignored uniformly — pagination is computed from our own layout — removing a
  ruby-only special case (verified byte-identical on the ruby sample).

### Performance

- **xlsx**: per-sheet render lookups (the full-sheet cell map, conditional-format
  compile, table/sparkline maps) are memoized per worksheet instead of rebuilt
  every scroll frame.
- **xlsx**: scroll/click cell lookup is O(log n) via cumulative-offset axes with
  binary search, replacing a linear scan that could walk ~1M rows.
- **pptx**: decoded image bitmaps are cached instead of re-decoding the inlined
  base64 on every render.

### Internals

- VRT regression mode + snapshot capture for local pixel-diff gating.
- The xlsx Rust parser (`lib.rs`, −75%) and TypeScript renderer (−31%) are split
  into focused modules.
- CI now validates every PR (WASM build, typecheck across all packages,
  build, ast-grep lint) and gates the npm publish on a clean typecheck.

## 0.40.0 — 2026-05-30

xlsx viewer UX release. Adds Excel-style sheet-tab navigation so workbooks with
more sheet tabs than fit the container width stay reachable. No parser or
rendering changes; docx / pptx are untouched.

### Features

- **xlsx (viewer)**: the sheet-tab bar hides its scrollbar, which left plain-mouse users (no trackpad / Shift+wheel) unable to reach tabs that overflow the container width. Added fixed Excel-style prev / next triangle buttons at the left of the tab bar. They scroll the tab strip one clipped tab per click — they do **not** change the active sheet — and grey out (disabled) at each end and when there is no overflow. Tabs now keep their natural width (`flex:none`) so the strip genuinely overflows, while `overflow-x:auto` is retained so trackpad / Shift+wheel scrolling still works. The two buttons span the row-header width so the tab strip starts in line with the data columns (offset by one inter-tab gap). Covered by a new Playwright interaction test (`packages/xlsx/tests/visual/tab-nav.spec.ts`).

### Notes

VS Code extension is bumped to 0.40.0 to stay in lockstep with the npm packages (no extension-specific changes this release).

## 0.39.0 — 2026-05-24

xlsx fidelity release. Six correctness fixes for chart and row-height
rendering surfaced by `demo/sample-1`'s Forest Inventory / Carbon & Growth
/ Biodiversity Index sheets. The chart-related fixes also extend the
shared `@silurus/ooxml-core` chart renderer, so pptx / docx consumers see
the same improvements (pptx demo VRT 9/9 still passes byte-identically).

### Fixes

- **xlsx**: the `customHeight="1"` gate on `<row ht>` added in 0.37.0 was too strict — `demo/sample-1` sheets 2-5 store `ht="36.95"` on row 2 without `customHeight`, and Excel renders that row at ~49 px (36.95 pt × 4/3), not the workbook default. Always honor `ht` and `defaultRowHeight` when present; `customHeight` is metadata about *how* the height was set, not a gate on whether to honor it. The same gate is removed from `sheetFormatPr@defaultRowHeight`.
- **chart**: `<c:catAx|valAx><c:spPr><a:ln><a:noFill>` (line-only hide, distinct from `<c:delete val="1"/>` which removes the entire axis) is now honored across line / bar / area / scatter / waterfall renderers. New `catAxisLineHidden` / `valAxisLineHidden` fields on `ChartData` / `ChartModel`; parser detects `<a:noFill>` under `<a:ln>` and each renderer gates its axis rule on it. `demo/sample-1` "Carbon & Growth" uses this to suppress the value-axis vertical line on the embedded line chart.
- **chart (line)**: series color resolution now falls back to `<a:ln><a:solidFill>` when `<c:ser><c:spPr>` has no direct `<a:solidFill>`. Line / scatter / radar series carry their color on the stroke fill; the previous lookup only checked the area fill, so explicit `<a:srgbClr val="2D6A4F">` overrides fell through to the theme accent rotation (the "Carbon & Growth" "Year" series rendered as accent1 #156082 blue).
- **chart**: legend swatch is now a horizontal line segment (instead of a filled rectangle) for line / stackedLine / stackedLinePct / radar / scatter chart types. Bar / area / pie keep the rectangle. Matches Excel's per-chart-type legend convention.
- **chart (radar)**: `<c:radarChart><c:radarStyle val>` (ECMA-376 §21.2.3.10) is parsed and threaded onto `ChartModel.radarStyle`. The renderer now only fills the polygon when `radarStyle === "filled"`; "standard" / "marker" / absent draw the line only. Without this every radar series was washed with a 25 % alpha fill.
- **chart (radar)**: per-series `<c:marker><c:symbol val="none"/>` is honored even when the chart-type style is `radarStyle="marker"` (series-level override wins, ECMA-376 §21.2.2.33). Missing data points (sparse `<c:val>` cache where ptCount > the supplied pts) are now skipped instead of synthesized as 0 — the polyline breaks on holes and only closes when every point is present. `demo/sample-1` "Biodiversity Index" omits idx 0 on every series; Excel draws an open polyline from Northridge to Hollowvale without bridging back through the top spoke.

### Notes

VRT references for `demo/sample-1` sheets 1 and 2 are now visibly stale relative to the corrected layouts (cumulative effect of the 0.37.0 pt→px row-height change and this release's `<row ht>` gate fix). The new renders match Excel; references need `UPDATE_REFS=1` once confirmed.

## 0.38.0 — 2026-05-23

Single pptx text-layout fix that affects any text body whose layout inherits a
non-zero `<a:spcBef>`. Demo VRT is unchanged (9/9 demo/sample-1 slides still
match), but the slide-5 chart in that deck now lines up the way PowerPoint
exports it instead of stacking the caption on top of the chart title.

### Fixes

- **pptx**: `<a:spcBef>` is the gap *between* paragraphs (ECMA-376 §21.1.2.2.6); PowerPoint suppresses it on the first paragraph of any text body because there is no preceding paragraph to space against. The renderer was applying it unconditionally for the first line of every paragraph including paragraph 0, pushing the text down by the inherited spcBef. `public/demo/sample-1.pptx` slide-5 surfaces this: the "Figure 1. Canopy cover index …" caption placeholder inherits a layout-level `spcBef=1000` (10 pt) from the slide layout's body lstStyle. With the unconditional spcBef the caption rendered ~10 px below the placeholder top and collided with the chart title "Canopy Cover Index" sitting just below (chart `graphicFrame@y` is only 93026 EMU = ~10 px below the placeholder). The fix gates `topGap` on `paraIdx > 0` in `buildLayout`.

### Author metadata

- npm package `author` switched from the GitHub `noreply` placeholder introduced in 0.37.0 to a dedicated `silurus.dev@gmail.com` address so consumers have a real reply path that isn't the maintainer's personal inbox. Applied across all 7 publishable packages (`root`, `core`, `pptx`, `xlsx`, `docx`, `node`, `markdown`); `vscode-extension` keeps using `publisher: silurus` with no author email.

## 0.37.0 — 2026-05-23

xlsx-focused fidelity release. Four small spec-correctness fixes that together
align the picture-bearing samples (calendars, dashboards with embedded clip art)
with what Excel actually renders — positions, proportions, italic flags — using
ECMA-376 §20.5.2.33 / §18.3.1.73 / §22.9.2 as the source of truth instead of
the empirical observations the renderer was previously holding onto. Demo VRT
references for `private/sample-10` (H7 sun emoji, G13 parasol+waves group) and
the right-side L–N emoji column now line up with their Excel exports; the
`demo/sample-1` Evergreen dashboard re-screenshot in the README reflects the
new row-height interpretation (rows render ~33% taller, so fewer fit per
1200×720 viewport — same as Excel). pptx / docx renderers untouched, but their
README images were re-captured at the same time so all three views come from
the same release.

### Fixes

- **xlsx**: `<xdr:twoCellAnchor editAs="oneCell">` pictures and shape groups now honour the saved EMU extent (`<xdr:spPr><a:xfrm><a:ext>` or `<xdr:grpSpPr><a:xfrm><a:ext>`) from the parser instead of deriving the rect from the from/to cell anchors. ECMA-376 §20.5.2.33 + Excel's "Move but don't size with cells" behaviour: with `editAs="oneCell"` Excel preserves the picture's saved size regardless of cell resizing, and the to anchor is only updated to track that fixed size. The previous from/to-derived rect would amplify any column-width / row-height discrepancy into a visible aspect-ratio drift (`private/sample-10` H7 sun rendered at 0.877 aspect vs Excel's 0.888; G13 parasol+waves at 2.06 vs 1.75). Parser now captures `editAs` + `nativeExtCx/Cy` on `ImageAnchor` / `ShapeAnchor`; renderer falls back to from/to for the default `twoCell` mode and any anchor missing the native ext.
- **xlsx**: column-width MDW lookup table for Meiryo UI 10/11 pt. When the host doesn't ship Meiryo UI (macOS), Canvas2D's `measureText` falls back to a narrower sans-serif and returns MDW≈7 for Japanese faces where Excel uses 8. The miscalculation cascaded: every column rendered ~12 % narrow, shifting every drawing anchor inside the sheet roughly one cell to the right of where Excel renders it. The new `MDW_TABLE` in `renderer.ts` overrides the measurement for the families where the fallback systematically under-measures (Meiryo UI / Meiryo) and lets other fonts (Yu Gothic 12 pt, where Canvas happens to land on 8) keep using the measurement.
- **xlsx**: row height `pt → px` conversion. ECMA-376 §18.3.1.73 specifies `<row ht>` in points; the renderer had been treating the value as already-resolved pixels because of an empirical observation on `private/sample-27`. That observation conflated two things — sample-27's rows lacked `customHeight="1"`, so Excel was ignoring the `ht` attribute entirely and falling back to the workbook default, not that `ht` was stored in pixels. The parser now honours `customHeight` (only records `ht` when the attribute is set), and the renderer applies the spec-correct `×4/3` conversion. The intrinsic default in the parser moves from 20 px to 15 pt (same display result) so both code paths share the same units.
- **xlsx**: ST_OnOff `val` attribute respected when parsing `<b>` / `<i>` / `<strike>` in font definitions. ECMA-376 §22.9.2: `<i val="0"/>` is an explicit *clear* override, not implicit "on". The parser previously treated the mere presence of the element as turn-on, which inverted the meaning of a differential format like `<dxf><font><b/><i val="0"/></font></dxf>` (which Excel reads as set-bold + clear-italic). `private/sample-10`'s calendar month-transition CF carries exactly that shape, and `C5` "6月7日" / `F11` "7月1日" were rendering as bold italic when Excel shows them as plain bold. The fix is a new `parse_st_on_off` helper applied across the three font-parsing sites in `styles.xml` (`<fonts>`, `<dxfs>`, rich-string `<rPr>`). DrawingML's attribute-form `<a:rPr b="1" i="1">` path is unaffected.

## 0.36.0 — 2026-05-19

Single security-surface change: the 512 MiB per-entry ZIP decompression cap that
backed the "zip-bomb safe" guarantee is now caller-configurable. Default is
unchanged, so renderers / VRT references / `demo/sample-*` outputs are
byte-identical to 0.35.0 — README screenshots were not refreshed for that
reason.

### Features

- **core / pptx / docx / xlsx**: viewer constructor option `maxZipEntryBytes` now overrides the per-entry ZIP decompression cap that backs the "zip-bomb safe" guarantee. Default stays at 512 MiB; raise it for legitimate decks with large embedded media, or lower it to tighten the budget for untrusted input. Plumbed through `PptxViewer` / `DocxViewer` / `XlsxViewer` constructors → worker `parse_*` messages → new `Option<u64>` argument on the `#[wasm_bindgen]` entry points (`parse_pptx`, `parse_docx`, `parse_xlsx`, `parse_sheet`, `extract_media`, plus the `*_to_markdown` variants). The Rust parsers consult the cap via a new shared `ooxml-common::zip` thread-local, replacing the three near-identical `const MAX_ZIP_ENTRY_BYTES: u64 = 512 * 1024 * 1024;` duplicates. Zero / negative values fall back to the default. Existing callers that omit the option see no behavior change.

## 0.35.0 — 2026-05-17

Two new companion packages (`@silurus/ooxml-node`, `@silurus/ooxml-markdown`) and an inline render of DOCX track-changes. Browser viewer renderers are unchanged for pptx / xlsx; for docx, the markup overlay only fires on runs that sit inside `<w:ins>` / `<w:del>` blocks, so `demo/sample-1.docx` (no tracked changes) renders byte-identically. README screenshots not updated for this reason. Zero runtime dependencies preserved.

### Features

- **node**: new `@silurus/ooxml-node` workspace package exposing Node-side parsers for all three formats (`parsePptx`, `parseDocx`, `parseXlsx`, `parseXlsxAllSheets`). Loads the workspace WASM artifacts via `fs.readFileSync` + `WebAssembly.Module` so there's no Web Worker or DOM dependency — works in CI, serverless, and CLI contexts. Includes a `renderSlideNode` helper that targets any user-supplied `Canvas` implementation (recommended: `skia-canvas`) and an `installImageBitmapShim` polyfill for the renderer's raster picture path. A first-pass `ooxml-thumbnail` CLI ships under `packages/node/bin/` (pptx-only; docx/xlsx pending font and image polyfill work).
- **pptx / docx / xlsx**: each format package now declares `./wasm` and `./wasm-binary` subpath exports so Node-side consumers (and bundlers) can locate the wasm-pack JS shim and the underlying `.wasm` file without reaching into `src/wasm/` paths.
- **docx**: ECMA-376 §17.13.5 track-changes (`<w:ins>` / `<w:del>`) now render inline. The Rust parser tags each `TextRun` produced inside a tracked block with `{ kind: 'insertion' | 'deletion', author, date }`; the renderer overlays the author-derived colour (8-hue stable palette hashed by author name), an underline for insertions, and a strikethrough for deletions. The new `RenderPageOptions.showTrackChanges` flag (default `true`) toggles the markup off for a "Final / No Markup" view. Deletion text inside `<w:delText>` is now surfaced (was silently dropped) alongside insertion text inside `<w:t>`. Public TS surface now also exposes the previously parser-only `Document.revisions` / `comments` / `footnotes` / `endnotes` fields (CHANGELOG 0.32.0) with proper TS types (`DocRevision`, `DocComment`, `DocNote`, `RunRevision`).
- **markdown**: new `@silurus/ooxml-markdown` workspace package exposing `pptxToMarkdown` / `docxToMarkdown` / `xlsxToMarkdown` as pure WASM calls (no JSON round-trip). The Rust `*_to_markdown` functions used to be native-only (mcp-server); they're now also `#[wasm_bindgen]`-exported so the same projection runs in browser, Node, or via the new `ooxml-md` CLI. Markdown output matches the v0.33.0 MCP projections byte-for-byte (titles via `placeholderType`, bullets via `<w:outlineLvl>`, pipe-table XLSX per sheet). Includes a node20-based GitHub Action under `packages/markdown/action/` for bulk-converting an entire repository's OOXML files in CI.
- **storybook**: new `PptxViewer/Markdown`, `DocxViewer/Markdown`, `XlsxViewer/Markdown` stories that load demo/sample-1 (or a user file), invoke the WASM-backed conversion, and display the markdown output alongside size / compression ratio / latency.

## 0.34.0 — 2026-05-16

Single xlsx-focused change. pptx / docx renderers are byte-identical to 0.33.2, and the xlsx grid render with no active selection is unchanged — header colors only diverge once the viewer holds a selection. No README screenshot updates because of this.

### Features

- **xlsx**: `XlsxViewer` now highlights the row / column headers that the current selection belongs to, matching Excel's two-tier indicator. Cell selection (`cells` mode) paints the row & column headers of the selected range in a slightly darker grey (`#e8eaed`). Whole-row / whole-column selection (`rows` / `cols` mode) paints the selection-axis headers in light blue (`#caddf6`) with a blue border (`#5b9bd5`) and the other axis in the grey accent. Select-all paints every header in light blue. Two new `RenderViewportOptions` fields (`selectedRowRange` / `selectedColRange`, each carrying `start` / `end` / `strong`) flow from the viewer through `XlsxWorkbook.renderViewport` into `renderer.renderHeaders`, where `drawColHeader` / `drawRowHeader` pick fill and stroke colors per index. Canvas re-render is now triggered alongside every `updateSelectionOverlay()` call so headers repaint in lock-step with the overlay border.

## 0.33.2 — 2026-05-12

### Features

- **mcp-server**: every tool now declares MCP `ToolAnnotations` hints (`readOnlyHint=true`, `idempotentHint=true`, `openWorldHint=false`). Clients that honour these hints (VS Code Copilot, Claude Desktop, …) can auto-approve calls without showing the per-call "このセッションで許可する / スキップ" confirmation that has been firing on every read since 0.32.0. Every tool we expose is a pure read of a local OOXML file — no filesystem mutation, no network, no external state — so the hints are unconditional.

## 0.33.1 — 2026-05-12

### Fixes

- **vscode-extension**: unlink the cached `ooxml-mcp-server` binary before overwriting it. The version-pin fix introduced in 0.32.1 first triggered an in-place rewrite on the 0.32.x → 0.33.0 upgrade, and macOS `amfid` caches the kernel's code-signing decision for an executable by path. Writing a new ad-hoc-signed binary (different content hash) over the existing file leaves the stale decision attached; the next exec is silently refused, dyld blocks before reaching `main()`, and VS Code logs `Waiting for server to respond to "initialize" request...` forever. `fs.promises.rm(dest, { force: true })` immediately before the writeFile severs the cache association so amfid evaluates the new file from scratch.

**Affected users on 0.33.0**: until you upgrade to 0.33.1, manually delete the cached binary and reload VS Code so the extension can prompt to (re)install:

```
rm ~/Library/Application\ Support/Code/User/globalStorage/silurus.office-open-xml-viewer/bin/ooxml-mcp-server*
```

## 0.33.0 — 2026-05-11

MCP-server-focused release introducing a **text-focused projection** tier alongside the rich structured tools. Renderer is unchanged from 0.32.1 (demo VRT 20/20 at 100% match).

### Features

- **mcp-server**: `pptx_to_markdown`, `docx_to_markdown`, `xlsx_to_markdown` — convert OOXML files to GitHub-flavoured markdown, designed for AI agents that need to *read* content efficiently rather than reason about layout. Each parser exposes a native `to_markdown_native(data)` projection that walks the already-parsed model and emits semantic markdown:
  - **PPTX**: slide titles via `placeholderType ∈ {title, ctrTitle}`, body shapes as nested bullets at the paragraph `lvl` depth, tables, chart summaries, speaker notes, comments. Auto-generated metadata placeholders (`sldNum`/`dt`/`ftr`/`hdr`) and decorative pictures/connectors are dropped.
  - **DOCX**: headings via `<w:outlineLvl>` → `#`-`######`, numbered/bullet paragraphs honour the resolved abstractNum format, tables with vMerge continuation, footnotes/endnotes collated as `[^N]: …`, comments as `> **author**: text`. Per-run `**bold**` / `*italic*` / `~~strikethrough~~` / `[link](url)` preserved with whitespace pulled outside the wrappers.
  - **XLSX**: `## SheetName` per sheet followed by a pipe table of the populated bbox, merged-cell continuation cells rendered empty, fully-empty middle rows trimmed, IEEE-754 ULP noise masked so `702.6` no longer renders as `702.5999999999999`.
- For demo/sample-1.pptx the markdown is ~21× smaller than the raw XML, ~3× smaller than the structured tools, and only ~8% bigger than the flat-text extractor.

### Fixes

- **mcp-server/xlsx**: `xlsx_get_cell_range`, `xlsx_get_formulas`, and `xlsx_search_cells` were matching the wrong CellValue serde tag (PascalCase `"Text"`/`"Number"` vs. the camelCase `"text"`/`"number"` actually emitted), silently returning empty strings for every cell value since these tools were introduced in 0.32.0. Same class of bug as the v0.32.0 `pptx_extract_text` fix. Caught while testing the new `xlsx_to_markdown` against demo/sample-1.xlsx; the regression window is exactly one release.

## 0.32.1 — 2026-05-11

Two bug fixes that surfaced shortly after 0.32.0. Renderer is unchanged from 0.32.0.

### Fixes

- **vscode-extension**: redownload the bundled `ooxml-mcp-server` binary when the extension upgrades. `resolveBinaryPath` previously kept any cached binary as long as it existed on disk, so after `silurus.office-open-xml-viewer` updated 0.31.0 → 0.32.0 the workspace kept running the old 0.31.0 binary indefinitely — silently missing the v0.32.0 fixes (the `pptx_extract_text` empty-text bug being the most visible). Now writes a sibling `<binary>.version` pin file at download time and forces a redownload on extension-version mismatch. Explicit user override paths are still honored unchanged. PATH fallback only applies on a clean install (no cache yet) so a stale globally-installed `cargo install`'d binary can no longer mask the version-pin check.
- **stories (xlsx / docx / pptx)**: the "Debug – raw parse JSON" story silently returned from the file-change handler when wasm `init()` had not yet resolved, leaving the placeholder visible forever. The change handler now `await`s the same init promise (idempotent + cached, so subsequent awaits resolve instantly) and shows a "Parsing `<filename>`…" status as soon as a file is picked, regardless of init latency.

## 0.32.0 — 2026-05-11

This release is **MCP-server-focused**. The renderer (xlsx / docx / pptx viewers) is byte-identical to 0.31.0 — confirmed by running the full demo VRT against the rebuilt WASM (xlsx 5/5, docx 6/6, pptx 9/9 at 100% match). No README screenshot updates because of this.

### Features

- **mcp-server**: 30 new tools, bringing the total from 14 to 41. The previous toolkit was limited to text extraction and cell reads; the new tools expose chart data, named ranges, conditional formats, sheet layout, table / picture / shape drill-down, paragraph run formatting, document outlines, comments, footnotes, track changes, data validations, slide notes, and inferred shape relations on PPTX slides.
- **mcp-server**: `pptx_get_shape_relations` infers connector hookups (with arrow direction when `headEnd` / `tailEnd` are arrows), bbox containment, overlap (with IoU), and axis-aligned alignment groups on a slide. Detection is purely spatial — `confidence: "inferred"` flags this — and uses the new shape `id` / `name` parser fields for stable referencing.
- **pptx-parser**: `<p:cNvPr @id @name>` and `<p:nvPr><p:ph @type @idx>` are now serialized on every `ShapeElement` as `id` / `name` / `placeholderType` / `placeholderIdx`. The placeholder fields fix `slide_title` resolution: agents can now filter for `placeholderType ∈ {"title", "ctrTitle"}` instead of returning whichever shape happens to be first in z-order.
- **pptx-parser**: `ppt/notesSlides/notesSlideN.xml` and legacy `ppt/comments/commentN.xml` (with author resolution from `ppt/commentAuthors.xml`) are now parsed and surfaced on each `Slide` as `notes` and `comments`. Modern Office365 threaded comments still TODO.
- **docx-parser**: `<w:outlineLvl>` is surfaced on `DocParagraph` (was internal in `ParaFmt` only). `<w:ins>` / `<w:del>` track-changes events are collected with author / date / text in `Document.revisions` (a non-disturbing second pass — body parse logic and rendering unchanged). `word/comments.xml`, `word/footnotes.xml`, and `word/endnotes.xml` are now parsed into `Document.comments` / `footnotes` / `endnotes`.
- **xlsx-parser**: `<dataValidation>` rules (ECMA-376 §18.3.1.32) are now parsed into `Worksheet.dataValidations`. Comment full text and resolved author are now in `Worksheet.comments`; `comment_refs` (used by the renderer for the red-triangle indicator) is derived from this list and remains stable.

### Fixes

- **mcp-server/pptx**: `pptx_extract_text`, `pptx_search_text`, and `pptx_get_slide_structure` had three latent bugs that all silently produced empty output: the helper matched run-tag strings (`"textRun" / "run"`) that don't exist (pptx-parser emits `"text"` / `"break"` after `rename_all = "camelCase"`); `slide_title` checked a `placeholderType` field that the parser hadn't been serializing yet; and table-cell extraction looked at `cell.paragraphs` instead of `cell.textBody.paragraphs`. All three are fixed with regression tests against sample-1.pptx.

## 0.31.0 — 2026-05-10

### Fixes

- **pptx**: `<a:bodyPr><a:spAutoFit/>` + `wrap="square"` interaction now matches ECMA-376 §20.1.10.5 / §20.1.10.7 — text wraps when its natural single-line width exceeds the bbox, otherwise the shape stays auto-fit at one line. PR #242 had unconditionally suppressed wrap on spAutoFit to keep sample-2 slide-13's "20代" textbox on one line, but that broke the much more common case (slide-16's right-column callouts: "認知拡大によりインバウンド案件が増加し…") where the same XML pattern is supposed to wrap. New `naturalWidthExceedsBbox()` pre-pass picks the right behaviour per shape.
- **pptx**: chartEx waterfall callout connectors now align with the candle's lower-left corner. PR #248 had over-shrunk top padding (8% → 6%), moving bar bottoms below the absolute-slide-coord callout tips. Solving the EMU geometry from sample-2 slide-8's "CS部門増員による人件費を計上" callout (`<a:prstGeom prst="callout1" adj3="-67286" adj4="95815">`) shows PowerPoint uses padT ≈ 12% with padB ≈ 14% — set those values.
- **pptx**: chartEx waterfall now honors `<cx:catScaling gapWidth>` (sample-2 slide-8: `gapWidth="0.8"`). Previously the bar/catGap ratio was hardcoded 0.55; now the parser reads the chartEx fraction, converts to legacy percentage form, and the shared renderer applies `barW = catGap / (1 + gapWidth/100)` (ECMA-376 §17.18.34) — same formula `<c:barChart>` already uses. Default 150% per spec when omitted.
- **core/chart**: `niceAxisMax` adds a step of breathing room when `dataMax / niceMax ≥ 0.9`, matching PowerPoint's stacked-bar auto-axis behaviour. sample-2 slide-16 (data 9715, niceMax 10000 = 97% fill) now snaps to 12000 so the bars don't spill past the right text column.
- **pptx**: chartEx waterfall data labels honor per-data-point colour overrides (`<cx:dataLabel idx><cx:txPr><a:solidFill>`) and position negative-value labels *below* the bar instead of above. sample-2 slide-8 negative steps `△ 52`, `△ 40`, `△ 108` now render in red (accent1) below their respective candles, matching PowerPoint.
- **pptx**: callout1 family `<a:ln><a:tailEnd type="oval">` is now drawn at the line's tip. Previously arrow ends were only rendered for `CONNECTOR_GEOMS`; sample-2 slide-8 callouts have a filled oval terminator that pointed nowhere. Per ECMA-376 callout1 gd, the line endpoints are `(x1, y1) = (w·adj2/100000, h·adj1/100000)` (attach) and `(x2, y2) = (w·adj4/100000, h·adj3/100000)` (tip).
- **pptx**: `<p:pic>` honors `<a:custGeom>` clipping. sample-2 slide-12's website inset image is now trimmed to the laptop silhouette (was previously overlaying the bezel).
- **pptx**: `<a:bodyPr numCol>` collapses to a single column when total content fits in one column, matching PowerPoint. sample-2 slide-13's 従来 box has `numCol="2"` but only 4 paragraphs — PowerPoint stacks them vertically, not 2+2. Pre-existing balanced split (#243) still kicks in for the 新機能 box (9 paragraphs that overflow).
- **pptx**: chart bar data labels honor `<c:dLbls><c:txPr><a:defRPr sz>` (was clamped at 11px by a `barW * 0.6` heuristic). Vertical (column) bar labels now centered horizontally on the bar — `drawBarDataLabel` was being called with `barW`/`barH` swapped, putting labels far to the right of each bar.
- **pptx**: every `LayoutPlaceholders` lookup with a by_idx map (`fill`, `font_size`, `blip_fill`, `stroke`, `color`, `line_spacing`) is now idx-strict per ECMA-376 §19.7.16 — a slide shape with `<p:ph idx="N">` may only inherit from the layout placeholder with the matching idx, never a sibling-by-type. Closes the gap that was already known about from the PR #241 `lookup_fill` fix.
- **pptx**: bullet color follows ECMA-376 §21.1.2.4 chain `<a:buClr>` → first run's color → paraDefault → bodyDefault. Previously skipped the first-run step, so bullets without explicit `buClr` rendered in the (often white) shape default and disappeared on darker styles.

### Features

- **pptx**: theme `<a:objectDefaults>` (txDef / spDef) inheritance for `<a:bodyPr>` defaults. `parse_shape` reads `<p:cNvSpPr txBox="1"/>` to pick the right defaults slot — txDef for true text boxes, spDef for placeholders / shape-with-text. Without this, the theme's declared `<a:spAutoFit/>` (etc.) didn't propagate to slide-level shapes that left attributes blank.
- **pptx**: `<a:bodyPr numCol>` / `<a:bodyPr spcCol>` (§20.1.10.34) — multi-column text body with balanced paragraph distribution.
- **pptx**: `<c:plotArea><c:layout><c:manualLayout>` (§21.2.2.32) — explicit plot-area placement now flows through `parse_legacy_chart` and the shared renderer; the bar chart honours it the way the scatter chart already did.

## 0.30.0 — 2026-05-10

### Features

- **pptx**: `<a:bodyPr numCol>` and `<a:bodyPr spcCol>` (§20.1.10.34) — multi-column text body. Paragraphs flow across N columns with a balanced `⌈N/numCol⌉` split so the right column lines up with the left at row level. Sample-2 slide-13's "ターゲット条件" / "新機能" textbox uses this to align 利用履歴 / 価値観 / 属性詳細 with 年齢 / 性別 / 居住地.
- **pptx**: `<a:bodyPr><a:spAutoFit/>` (§20.1.10.5) now disables horizontal wrap. spAutoFit means the *shape* grows to fit the text, so the bbox stops being a wrap boundary — mixed-size sequences like "20代" or "YoY+11.9%" stay on one line.
- **pptx**: theme `<a:objectDefaults>` inheritance (§20.1.6.7). `<a:txDef>` / `<a:spDef>` bodyPr defaults now flow through to slide-level shapes that leave attributes blank. `parse_shape` reads `<p:cNvSpPr txBox="1"/>` to choose the right defaults slot — txDef for true text boxes, spDef for placeholders / shape-with-text — so theme `<a:spAutoFit/>` doesn't bleed onto wrapping shapes.
- **pptx**: `<p:pic>` `<a:custGeom>` clipping (§20.1.9.8). Pictures with a custom-geometry path are clipped to that silhouette before drawing — fixes sample-2 slide-12 where the website inset image was overlaying the laptop bezel instead of being trimmed inside it.
- **pptx**: `<c:legend><c:legendPos>`, `<c:barChart><c:gapWidth>`, `<c:overlap>`, `<c:dLblPos>`, `<c:dLbls><c:txPr>` font color, `<c:dLbls><c:numFmt>`, `<c:valAx><c:numFmt>`, and ChartEx `<cx:axis hidden>` now flow from the parser through to the renderer (sample-2 slides 7 + 8). xlsx already exposed these; pptx had been quietly dropping them.
- **pptx**: callout1 family preset (`callout1` / `bordercallout1` / `accentcallout1` / `accentbordercallout1`) attach/tip pairing fixed to the ECMA-376 (Y, X) convention from `presets.json`. Sample-2 slide-8's connector callouts now point at the correct bars.
- **core/chart**: waterfall chart honors `valAxisHidden` (skips gridlines, tick labels, and the L-frame's left segment). `dataMin = 0` when all bars are non-negative so bar bases sit on the x-axis instead of floating above it (sample-2 slide-8).
- **core/chart**: bar data labels now read `chart.dataLabelFontSizeHpt` to match the file's specified size; the previous `barW * 0.6` heuristic stayed clamped at 11px regardless of XML.
- **rust**: `ooxml_common::chart` module extracted with shared chart-XML probes (`extract_legend`, `extract_axis_min_max`, `axis_is_deleted`, `extract_chartex_axis_hidden`, `extract_data_label_font_color`, …). pptx and xlsx parsers now call into one place so future field additions stay in lockstep. New `ColorResolver` trait keeps theme-aware colour resolution per-crate while sharing the DOM walks.

### Fixes

- **pptx**: data label horizontal centering on column-style bar charts. `drawBarDataLabel` was being called with `(barW, barH)` swapped where it expected `(barL=length, barW=thickness)`, so `cx = bx + barW/2` ended up using the bar's HEIGHT and pushed every label far to the right. Vertical (column) charts now centre labels on the bar centre as PowerPoint does.
- **pptx**: `LayoutPlaceholders` lookups (`fill`, `font_size`, `blip_fill`, `stroke`, `color`, `line_spacing`) are now idx-strict per ECMA-376 §19.7.16. When the slide-level shape carries `<p:ph idx="N">` the only valid layout source is the placeholder with the matching idx; the previous fall-through-to-`by_type` was leaking sibling-placeholder values onto unrelated slots (sample-2 slide-4's header strip rendered grey because layout10 idx=13's gray fill was bleeding onto idx=12).
- **pptx**: bullet color inheritance follows ECMA-376 §21.1.2.4.4 / §21.1.2.4.10: `<a:buClr>` → first run's color → paraDefault → bodyDefault. Previously the chain skipped the first-run step and bullets without explicit `buClr` rendered in whatever `<p:style><a:fontRef>` resolved to (white on slide-13's bullet boxes — invisible).
- **pptx**: `parse_text_body` no longer breaks a non-whitespace token away from preceding non-whitespace content on the same line, matching PowerPoint's `ST_TextWrappingType` "square" behavior for sequences like "YoY+11.9%".

### Refactors

- **rust**: `pptx-parser` and `xlsx-parser` chart-XML extractors deduplicated via the new `ooxml_common::chart` module. ~150 lines of overlapping bodies removed; the same parser now feeds both pptx and xlsx ChartElement variants.

## 0.29.1 — 2026-05-10

### Fixes

- **docs**: Storybook Introduction page (GitHub Pages) showed broken screenshots because `docs/images/` are bundled via `import` in `.storybook/Introduction.mdx`. Retook all three screenshots using `canvas.toDataURL()` (canvas-only, no Storybook UI chrome) and triggered a fresh deploy.

## 0.29.0 — 2026-05-10

### Features

- **docx**: section breaks — `continuous` (no page break), `oddPage`, `evenPage` (§17.18.79 `ST_SectionMark`). Parity breaks pad a blank page when the new section would otherwise start on the wrong side.
- **docx**: `<w:ruby>` furigana annotations (§17.3.4) rendered above base text at `<w:hps>` font size. Line height expands uniformly across lines that carry ruby so annotations never overlap.
- **docx**: text inside drawing shapes (`<wps:txbx>`) with `lIns/tIns/rIns/bIns` insets (§21.1.2.1.1) and `wps:bodyPr @anchor` vertical alignment (`t / ctr / b`).
- **docx**: anchor shape positioning — `<wp:positionH/V relativeFrom="…">` full container set (page / margin / leftMargin / rightMargin / topMargin / bottomMargin / paragraph / line — §20.4.3.4); `<wp:align>` horizontal/vertical alignment (§20.4.3.1); `<wp14:pctPosH/VOffset>` percentage positioning (§20.4.2.7); `<wp14:sizeRelH/V>` percentage size overriding `<wp:extent>` (§20.4.2.18–19). `<mc:AlternateContent>/<mc:Choice Requires="wp14">` wrappers are resolved correctly.
- **docx**: wgp group shape transform — `grpSpPr/xfrm chOff/chExt → off/ext` scale applied to child shapes (§20.1.7). Each child's offset and size are converted from child-coord-space to page EMU using the group's sx/sy factors.
- **docx**: font family classification from `word/fontTable.xml` (§17.8.3.10). Parser reads `<w:font><w:family w:val="roman|swiss|modern|…"/>` and exposes it as `fontFamilyClasses` in the document JSON. The renderer uses this as the authoritative serif/sans-serif/monospace source, falling back to name-pattern matching only for fonts absent from the table.
- **docx**: preset geometry shapes via `core.buildShapePath` — shares the full catalog (ellipse / roundRect / triangles / arrows / callouts / ribbons / flowchart / …) with the pptx renderer.
- **docx**: `<a:theme>` fill references (`fillRef idx`) resolve through the theme's `fillStyleLst` / `bgFillStyleLst` with scheme-colour recolouring.

### Fixes

- **docx**: `bodyPr` inset defaults corrected to ECMA-376 §21.1.2.1.1 values — lIns=rIns=91440 EMU (7.2pt), tIns=bIns=45720 EMU (3.6pt). Previous `unwrap_or(0.0)` caused text frames to overlap their shape borders when attributes were absent.
- **docx**: ruby paragraph line height snaps to integer docGrid pitches (§17.6.5) to prevent cumulative drift across multi-line ruby paragraphs.
- **docx**: ruby paragraphs split across pages correctly when the paragraph doesn't fit on a single page.
- **docx**: `<w:lastRenderedPageBreak/>` honored in ruby paragraphs where self-paginator line-height drift is largest.
- **docx**: requested font family is preserved verbatim as the first CSS font-stack entry; fallback chain adds appropriate Japanese serif/sans-serif fonts.
- **docx**: `DocRun::Break.break_type` serialised as camelCase (`lineBreak` / `pageBreak` / `columnBreak`) to match TS consumer expectations.

### Refactors

- **core**: `buildShapePath` and shape-path helpers moved from `@silurus/ooxml-pptx` into `@silurus/ooxml-core` so DOCX and PPTX share one preset-geometry catalog.
- **rust**: `ooxml-common` crate extracted for colour transform helpers shared between the pptx and docx parsers.

## 0.28.0 — 2026-05-10

### Features

- **pptx**: parse `a:hlinkClick` on text runs and resolve to URLs via slide _rels (ECMA-376 §21.1.2.3.5). Hyperlink runs now also pick up the theme `hlink` colour and render with a forced underline. `Presentation.hlinkColor` / `RenderContext.themeHlinkColor` are exposed to consumers.
- **pptx**: full `rPr` underline-style enum (`single` / `double` / `singleAccounting` / `doubleAccounting` / `dotted` / `dotDash` / `dotDotDash` / `dash` / `dashLong` / `wavy` / `wavyDbl` and the `*Heavy` variants — ECMA-376 §21.1.2.3.16). New `drawTextDecoLine` helper handles dashed / dotted / wavy / double / heavy in both rich-text and plain-text paths.
- **pptx**: per-run `uFill` underline colour (§21.1.2.3.20) — the line can render in a separate colour from the glyph.
- **pptx**: `vertAlign` superscript / subscript (§21.1.2.3.13), caps `all` / `small` (§21.1.2.3.13), letter spacing `spc` (§21.1.2.3.5), and `strike="dblStrike"` two-line strikethrough (§21.1.2.3.10) all flow through to the renderer.
- **pptx**: `rPr > a:ea` East Asian typeface (§21.1.2.3.7) — CJK glyphs in mixed-script runs now use the theme / explicit ea font instead of falling back to the latin one.
- **pptx**: pattern fill (`a:pattFill`, §20.1.8.40 / §20.1.10.59) ships 30 preset bitmaps (`pct5`–`pct90` / `horz` / `vert` / `cross` / `diag*` / `grid` / `brick` / `check` / `trellis` etc.) tiled via `CanvasPattern`.
- **pptx**: `a:glow` (§20.1.8.17) renders as a coloured Canvas shadow with zero offset; `a:innerShdw` (§20.1.8.21), `a:softEdge` (§20.1.8.31), and `a:reflection` (§20.1.8.27) are now parsed (rendering for those three lands in a follow-up release). `apply_color_transforms` also gained `alphaModFix` / `alphaMod` / `alphaOff` so existing `outerShdw` colours emitted with `alphaModFix` honour their alpha.
- **pptx**: compound stroke styles `<a:ln cmpd="dbl|thinThick|thickThin|tri">` (§20.1.8.42) are parsed for every shape and rendered for straight lines / connectors. The base centre stroke is erased with `destination-out` before the sub-lines paint so dash / arrow heads / glow remain consistent.
- **pptx**: `formatAutoNum` (§20.1.10.61) covers all symmetric Plain / Period / ParenR / ParenBoth variants for arabic, alphaLc / Uc, romanLc / Uc, plus arabicDb (full-width digits). 8 → 22 schemes.
- **xlsx**: rPr / cell font `<vertAlign>` (§18.4.6) and `<u>` enum (§18.4.13) — superscript / subscript apply `~65%` size + baseline shift; `double` / `doubleAccounting` underline draws as two parallel lines via the new `drawTextDecoLine`.

### Fixes

- **xlsx renderer**: default `fg` / `bg` colours for `<patternFill>` when the colour children are absent (ECMA-376 §18.8.20). Excel emits `darkHorizontal` / `darkVertical` etc. without explicit colours; the prior truthy-check on `fgColor` rendered them as nothing. Same fix flows through merged-anchor cells via the new `paintCellPatternFill` helper.
- **xlsx renderer**: every preset `patternType` now ships an explicit 8×8 (or 12×12 for matched-line-count `*Horizontal` / `*Vertical` / `*Grid`) bitmap tuned by sight against Excel's actual output. Gray family (`gray0625` → `darkGray`) reads as a continuous dot-density gradient (~6% → ~75%) starting from the `gray0625` motif and adding dots at each tier; directional hatches (`*Horizontal` / `*Vertical`) match dark / light line counts at the same pitch with `dark*` using a 2-px-thick bar and `light*` a 1-px line; `darkGrid` renders as a 2×2 checker, `lightGrid` as a wider 4-px-pitch grid.
- **xlsx renderer**: `hatchPattern` now pre-bakes `pat.setTransform(scale(1/sx, 1/sy))` so each source bit lands on exactly one destination *device* pixel at integer scales (`scale=2`, retina), and tiles at native resolution at non-integer scales (`scale=1.5`) instead of triggering Canvas's bilinear pattern resampler — which previously smeared `lightHorizontal` into a uniform half-tone. Cache key includes the rounded scale so two render passes at different scales don't collide.
- **xlsx renderer**: render `<diagonal style="double"/>` borders as two parallel lines along the diagonal's perpendicular (ECMA-376 §18.18.3). Diagonals previously fell back to a single line.
- **xlsx viewer**: selection overlay aligns with cell borders at any `cellScale`. The renderer rounds each cell's scaled width per-cell; `viewer.getCellRect` / `updateSelectionOverlay` / `updateSpacerSize` now mirror the same per-cell rounding, eliminating the up-to-several-pixel drift visible at non-integer scales.

### Docs

- README feature support table reflects all of the above. PowerPoint animations / transitions are explicitly marked "Not planned" per scope.

## 0.27.0 — 2026-05-08

### Features

- **vscode-extension**: auto-install integration for `ooxml-mcp-server`. When the workspace contains an `.xlsx`, `.docx`, or `.pptx` file, the extension offers to enable the MCP server so AI agents (Copilot Agent, Claude, etc.) can read those files via dedicated tools instead of unzipping XML by hand. The binary is downloaded on demand from GitHub Releases (~5 MB, SHA256-verified) into the extension's globalStorage; existing `cargo install` / Homebrew users on `PATH` are reused as-is. New settings: `ooxmlViewer.mcpServer.enabled` (`auto` / `always` / `never`) and `ooxmlViewer.mcpServer.binaryPath`. Requires VS Code 1.101+ for the finalised MCP API.
- **mcp-server**: each release now ships prebuilt binaries for macOS (arm64 / x64), Linux (x64 / arm64), and Windows (x64) on the GitHub Release page, removing the Rust toolchain requirement for end users.

## 0.26.0 — 2026-05-08

### Fixes

- **xlsx renderer**: pick the higher-precedence ST_BorderStyle (none<hair<dotted<…<medium<thick<double) when two adjacent cells specify a border on the shared edge. Previously the lower / right cell's thinner top / left would partially erase the upper / left cell's medium or thick edge — most visible on sample-27 row 9 where the medium top was shown as roughly the same weight as the thick bottom even though the styles differed. ECMA-376 §18.3.1.4 doesn't spell out conflict resolution, but Excel renders the stronger style at a conflict.
- **xlsx renderer**: render `hair` as a 1-px on / 1-px off dashed pattern instead of a faint solid line. ECMA-376 §18.18.3 ST_BorderStyle "hair" is the finest dashing in Excel's border picker; the previous solid render was indistinguishable from `thin` (e.g. sample-27 G13 outer frame).
- **xlsx renderer**: close `double`-border corners when the lower / right cell has to redraw the over-painted segment. The inherited top / left now uses the upper / left cell's outer-vs-inner extension so the line restored after the lower cell's fill is the *outer* (extended) one — eliminating 1-px gaps at the four outer corners (visible on isolated double-bordered cells such as sample-27 E5).
- **xlsx renderer**: widen `medium` (1.5 → 2) and `thick` (2 → 3) `lineWidth` to match Excel's pt convention (thin=1pt / medium=2pt / thick=3pt). Previously medium and thick both rasterised to roughly a 2-pixel band on canvas, so a row with medium-on-top and thick-on-bottom (e.g. sample-27 row 9 driven by `thickBot` / `thickTop` row attributes) read as the same weight.

### Tooling

- **vrt**: dropped the GitHub Actions VRT workflow and rebuilt the flow as local-only. The `private/sample-*` fixtures are not redistributable so cannot be committed; running VRT on CI provided no signal beyond `demo/sample-*`. `pnpm vrt` now expects the developer to have private fixtures locally and gates reference updates behind `UPDATE_REFS=1`.

## 0.25.0 — 2026-04-30

### Breaking Changes

- **pptx**: `PptxViewer` constructor signature changed from
  `new PptxViewer(container: HTMLElement)` to `new PptxViewer(canvas: HTMLCanvasElement)`.
  Callers must now create and place the `<canvas>` element themselves; the viewer
  wraps it internally (same reparent pattern as `DocxViewer`). `XlsxViewer` keeps
  its `container: HTMLElement` argument because it owns a sheet-tab DOM bar in
  addition to the grid canvas.

  **Migration**:
  ```diff
  -const pptx = new PptxViewer(document.getElementById('pptx-container')!);
  +const canvas = document.getElementById('pptx-canvas') as HTMLCanvasElement;
  +const pptx = new PptxViewer(canvas);
  ```

### Features

- **docx**: `DocxViewer` / `DocxDocument.load` now accept a
  `useGoogleFonts?: boolean` option matching the existing PPTX / XLSX shape.
  When `true`, the viewer preloads Google Fonts substitutes for theme-declared
  typefaces (`<a:fontScheme><a:majorFont|minorFont><a:latin>`) so canvas text
  measurement matches Word's. Default `false` to avoid third-party requests.
- **core**: `LoadOptions` and `preloadGoogleFonts` are now exported from
  `@silurus/ooxml-core`. The three format packages (`docx`, `pptx`, `xlsx`)
  re-export their own `LoadOptions` from this shared shape so an application
  can pass the same options object to any viewer.
- **docx parser**: theme `majorFont` / `minorFont` (Latin axis) are now
  serialized into the parsed `Document` JSON. Existing renderer behavior is
  unchanged; the new fields are read by `DocxDocument.load(...,
  { useGoogleFonts: true })` to drive font preload.

### Bug Fixes

- **docx**: wrapper now sets `vertical-align:top` and forces
  `canvas { display: block }` to eliminate the ~6 px baseline-descender gap
  that previously let the host container's background color show through
  below the rendered page.
- **pptx**: same baseline-gap fix applied to `PptxViewer`'s wrapper and to
  the low-level `renderSlide(canvas, ...)` path so direct callers do not
  inherit the gap either.

## 0.24.3 — 2026-04-30

Documentation-only patch standardizing the `Viewer.load` examples across
all three formats.

- **Documentation** (`README.md`, Storybook):
  - **README Quick Start + framework examples now show `viewer.load(url)`
    for PPTX**: previously the README and the six framework code samples
    (React / Vue / Angular / Svelte / SolidJS / Qwik) demonstrated the
    PPTX viewer being driven through a manual
    `fetch(url).then(r => r.arrayBuffer()).then(viewer.load)` dance,
    while the DOCX and XLSX examples passed the URL string directly to
    `viewer.load(url)`. The asymmetry was misleading: `PptxViewer.load`
    has always accepted `string | ArrayBuffer` and internally calls
    `fetch + arrayBuffer` for the string form, identical to
    `DocxViewer` and `XlsxViewer`. Updated all examples to the
    URL-string form so the three viewers read the same way (PR #176).
  - **Storybook `buildViewerUI` helpers (PPTX, XLSX) pass the URL
    directly**: matched the existing DOCX `buildViewerUI` style by
    dropping the manual fetch + ArrayBuffer step and letting the viewer
    do the network call itself (PR #176).

## 0.24.2 — 2026-04-30

Patch release fixing a centerContinuous regression introduced by the
0.23.0 row-z-order fix.

- **XLSX engine** (`packages/xlsx`):
  - **centerContinuous internal verticals stay hidden** (ECMA-376
    §18.18.40 ST_HorizontalAlignment): the row-z-order repair added in
    0.23.0 — which inherits the cell-to-the-left's `xf.right` as the
    current cell's `left` when the latter is unset — also fired for the
    *empty* left edges that the centerContinuous block deliberately
    nulled, re-introducing the internal verticals between e.g. A3-D3 and
    E3-H3 in sample-27. Gate the inherit pass on
    `!suppressLeftGridCol.has(ci)` so cells participating in a
    centerContinuous run keep the run reading as one visual span. The
    top-inherit doesn't need the guard because centerContinuous only
    suppresses verticals (PR #174).

## 0.24.1 — 2026-04-30

Patch release fixing column-width pixel conversion for files whose Normal
style is not Calibri 11 pt.

- **XLSX engine** (`packages/xlsx`):
  - **Max Digit Width derived from the workbook's Normal-style font**
    (ECMA-376 §18.3.1.13): the renderer previously hard-coded `MDW = 8`
    (the value for Calibri 11 pt at 96 DPI), so files whose Normal style
    points to a different face produced columns at the wrong pixel width.
    The parser now resolves `<cellStyleXfs>[0].fontId` →
    `<fonts>[fontId].name.val` / `.sz.val` and exposes
    `Worksheet.defaultFontFamily` / `defaultFontSize`. The renderer
    measures the actual maximum digit width using Canvas2D's
    `measureText` (cached per `(family, sizePt)` key) and threads it
    through `RenderContext`. `colWidthToPx(w, mdw?)` now accepts MDW as
    a parameter; both `renderer.ts` and `viewer.ts` pass the resolved
    value. For Meiryo UI 10 pt the measured MDW is ≈ 6 px, so e.g.
    sample-10.xlsx column C (`width="21.125"` chars) now renders at
    127 px to match Excel — was ~174 px before. Calibri 11 pt files are
    unchanged (MDW measurement still ≈ 8) (PR #172).

## 0.24.0 — 2026-04-30

Minor release fixing spurious horizontal borders inside None-style Excel
tables and exposing column-level DXF references on `TableInfo`.

- **XLSX engine** (`packages/xlsx`):
  - **Skip the table-style overlay for "None"-style tables**
    (ECMA-376 §18.5.1.4): when `<tableStyleInfo>` has no `name` attribute
    the table uses the "None" style — no visual table formatting overlay
    should be applied. The previous renderer always entered the overlay
    block, whose fallback `else` branch drew a horizontal accent rule on
    every cell of the table. The Rust parser now defaults `style_name` to
    `""` (instead of `"TableStyleMedium2"`) when `name` is absent, and
    `buildTableStyleMap` skips tables with empty `styleName`. Eliminates
    the spurious horizontal borders that were visible across all 13 None-
    style tables of sample-7.xlsx (PR #167).
  - **Spec-faithful cell-border rendering**: an interim `suppressEdge`
    heuristic that tried to hide the leftmost-totals-cell xf borders for
    None-style tables (PR #168/#169) was reverted — those borders are
    legitimate user-set formatting per ECMA-376 §18.8.45 and Excel does
    render them. The B/C boundary across rows 50-60 is now a uniform
    thick teal vertical line, supplied by `B.right=thick` on most rows
    and `C.left=thick` on totals rows (same theme=5 colour at the same
    column boundary) (PR #170).
  - **Column-level DXF references** (ECMA-376 §18.5.1.3 `tableColumn`):
    the parser now exposes `TableInfo.columns: TableColumnInfo[]` with
    each column's `dataDxfId` / `headerRowDxfId` / `totalsRowDxfId`. The
    renderer does not consume them yet (Excel pre-bakes column DXF
    results into the cell `xf` for the common case), but the data is
    available for future named-style overlay logic that needs to layer
    column-specific DXFs on top of `wholeTable`/`headerRow` overlays
    (PR #170).

## 0.23.0 — 2026-04-30

Minor release adding drawing-shape text rendering for XLSX and correcting
column-width pixel conversion for Calibri 11pt.

- **XLSX engine** (`packages/xlsx`):
  - **Shape textboxes rendered**: stand-alone `<xdr:sp>` elements in
    `<xdr:twoCellAnchor>` (i.e. textboxes not inside a `<xdr:grpSp>` group)
    are now parsed and drawn. The parser extracts `<xdr:txBody>` content —
    paragraph alignment, per-run bold/italic/size/color/font — and the
    renderer draws them with word-wrap and body anchor support
    (ECMA-376 §20.5.2, §20.1.7.2).
  - **Theme fill / text-color fallback**: when a shape has no explicit
    `<a:solidFill>` in `<xdr:spPr>`, the fill color and default text color
    are now resolved from `<xdr:style>/<a:fillRef>` and `<a:fontRef>`
    (theme accent/lt/dk slots), matching Excel's style-inheritance chain.
  - **Vertical centering fix**: `drawShapeText` with `anchor="ctr"` now
    correctly centers the text block regardless of whether `blockH > innerH`
    — the previous `Math.max(0, …)` clamp caused text to appear
    top-aligned in those cases.
  - **Row-border z-order fix**: each cell now inherits the bottom edge of
    the cell directly above as its own top edge, so the uniform thick
    bottom-border spanning D2–Q2 is no longer overdrawn by the next row's
    `fillRect` pass (PR #164).
  - **MDW corrected to 8** (ECMA-376 §18.3.1.13): the Max Digit Width
    constant was updated from 7 to 8 to match Canvas2D measurements of
    Calibri/Carlito 11pt at 96 DPI and the actual column EMU widths that
    Excel 365 writes into drawing XML. This makes the default 8-char column
    64 px (matches Excel 100% zoom) and fixes drawing-anchor `colOff` values
    that exceeded the column width with MDW=7 (PR #165).
    ⚠ VRT reference images will differ — column widths are ~14 % wider.

## 0.22.1 — 2026-04-29

Patch release. Fix a visible layout shift on the Storybook demo when
the user first scrolled.

- **XLSX engine** (`packages/xlsx`):
  - **Force every Carlito / Caladea FontFace to actually load before
    paint**: `document.fonts.load("16px Carlito")` only triggers the
    sub-ranges that match characters already present in the live DOM.
    Canvas-only text didn't qualify, so on systems without Calibri the
    first paint fell back to sans-serif metrics and the moment a scroll
    re-rendered, the browser had lazy-loaded the substitute and switched
    to its real metrics — a visible reflow. Iterate `document.fonts` for
    the requested families and call `face.load()` directly, bypassing
    the unicode-range gating.

## 0.22.0 — 2026-04-29

Minor release rolling up the v0.21.x XLSX engine work and refreshing the
README screenshot.

- **Assets**:
  - Re-captured `docs/images/xlsx.png` at 1886×1064 (was 1246×735) so
    the xlsx column in the README screenshot table matches the docx /
    pptx column widths instead of rendering visibly narrower.
- **XLSX engine** (cumulative since 0.21.0):
  - `centerContinuous` runs hide their internal default gridlines and
    explicit cell borders, leaving only the outer perimeter visible —
    matching Excel's merged-cell-style appearance (PRs #152, #153,
    #155, ECMA-376 §18.18.40).
  - `defaultColWidth` derived from `baseColWidth` when the file omits
    the explicit attribute (PR #156, ECMA-376 §18.3.1.81).
  - `defaultRowHeight` honored only when `customHeight="1"` is set;
    otherwise the renderer falls back to its 20-px intrinsic baseline,
    matching Excel (PR #157).
  - Row heights treated as 1:1 display pixels rather than the nominal
    point size — Excel writes the resolved pixel value into `ht`, so
    the previous 4/3 conversion produced rows ~33 % too tall (PR #158).
  - `double` border style (ECMA-376 §18.18.3 ST_BorderStyle) now
    rendered as two parallel 1-px lines with closed corners (PRs #158,
    #159).

## 0.21.3 — 2026-04-29

Patch release. XLSX cell sizing, border-style coverage, and
`centerContinuous` run accounting fixes.

- **XLSX engine** (`packages/xlsx`):
  - **`centerContinuous` run split at value-bearing anchors**: ECMA-376
    §18.18.40 says spanned cells reference the same style id while only
    the anchor holds a value. Two adjacent anchors therefore form two
    separate runs, with the border between them visible. The renderer
    now closes the previous run and starts a fresh one whenever it
    encounters a centerContinuous cell that itself carries a value
    (PR #155).
  - **`defaultColWidth` derived from `baseColWidth`**: ECMA-376
    §18.3.1.81 specifies that when `<sheetFormatPr>` provides
    `baseColWidth` but no `defaultColWidth`, the default column width
    is `baseColWidth + 5 px / maxDigitWidth` characters (4 px margin +
    1 px gridline). The Rust parser now applies that fallback so
    sample-27.xlsx (`baseColWidth="10"`, no `defaultColWidth`) renders
    columns at 75 px instead of the previous 8.43-char baseline
    (PR #156).
  - **`defaultRowHeight` honored only when `customHeight` is true**:
    ECMA-376 §18.3.1.81 `customHeight` describes the
    `defaultRowHeight` attribute as informational unless the flag is
    set; Excel falls back to its intrinsic 20-px baseline otherwise.
    The parser now matches that behavior (PR #157).
  - **Row heights treated as display pixels (1:1)**: Excel writes row
    heights as the resolved display-pixel value rather than the
    nominal point size — `defaultRowHeight="20"` renders 20 px,
    `ht="21"` with `thickBot` renders 21 px, etc. The renderer's
    pt→px multiplier is dropped for row metrics (the 4/3 conversion
    is preserved for fonts, indent, and line-height) and the parser
    intrinsic moves from 15 → 20 (PR #158).
  - **`double` border style** (ECMA-376 §18.18.3 `ST_BorderStyle`):
    previously rendered as a single line because the dispatcher only
    handled thick / medium / dashed-family / dotted / hair. Now drawn
    as two parallel 1-px lines flanking the cell edge with closed
    corners — outer pair extended past corners by 1 px so adjacent
    doubled edges meet outside, inner pair trimmed by 1 px so the
    perpendicular inner segments meet exactly at the inner corner
    (PRs #158, #159).

## 0.21.2 — 2026-04-29

Patch release. XLSX `centerContinuous` border rendering fixes.

- **XLSX engine** (`packages/xlsx`):
  - **Default gridlines hidden inside `centerContinuous` runs**: a
    contiguous run of cells with `horizontal="centerContinuous"` is now
    rendered as a single visual span — internal default gridlines are
    suppressed so the centered text reads as one (PR #152, ECMA-376
    §18.18.40).
  - **Explicit cell borders also hidden inside `centerContinuous`
    runs**: matching Excel's behavior, internal `left`/`right` borders
    of cells inside a centerContinuous run are masked, leaving only the
    outer perimeter visible — even when the run cells carry an
    explicit thin/medium/thick box border (PR #153).

## 0.21.1 — 2026-04-29

Patch release. Re-capture `docs/images/xlsx.png` at the correct landscape
dimensions (1246×735) — the 0.21.0 update accidentally shipped a
narrow 668×1200 portrait crop.

## 0.21.0 — 2026-04-29

Patch-level release. XLSX overflow rendering fixes and refreshed project icon.

- **XLSX engine** (`packages/xlsx`):
  - **`centerContinuous` overflow**: when text was wider than the
    selection range, it was clipped at the range boundary. Excel keeps
    overflowing the text symmetrically into adjacent empty cells, so the
    renderer now extends the draw rect using the same logic as
    `center` alignment (PR #148, ECMA-376 §18.18.40).
  - **Neighbour fill no longer overpaints overflow text**: cell text is
    drawn in a deferred second pass after every cell's background, so
    e.g. a left-aligned overflow stays visible on top of an adjacent
    cell with a non-default fill — matching Excel's z-order (PR #148).
- **Assets**:
  - Refreshed `docs/images/icon.png` and the VS Code extension icon
    (PR #149).

## 0.20.0 — 2026-04-28

Minor release. Built-in PowerPoint table styles and additional XLSX cell alignments.

- **PPTX engine** (`packages/pptx`):
  - **74 built-in table style presets**: all PowerPoint ribbon table styles
    (Themed 1/2, Light 1/2/3, Medium 1/2/3/4, Dark 1/2 × accent variants)
    are now resolved from a hard-coded GUID catalog when no
    `ppt/tableStyles.xml` definition is present. Fills and borders are
    computed directly from the presentation theme (PR #146,
    ECMA-376 §19.3.1.39; GUID catalog from LibreOffice MPL 2.0 source).
- **XLSX engine** (`packages/xlsx`):
  - **Cell alignment — `centerContinuous`, `fill`, `distributed`,
    `justify`, `readingOrder`**: five additional `<xf alignment>` modes
    are now parsed and applied during cell rendering (PR #145).

## 0.19.0 — 2026-04-27

Minor release. Spec-faithful improvements to scatter chart rendering
on the XLSX side and an Excel-matching font cascade for cell text.

- **PPTX engine** (`packages/xlsx`, `packages/core`):
  - **Scatter X-axis position**: parse `<c:catAx><c:crosses>` /
    `<c:crossesAt>` and draw the X-axis line at the resolved Y
    coordinate (`autoZero` → `toY(0)`). The Vertex42 "Project
    Timeline" template puts milestones above and tasks below the
    timeline ruler — that finally renders correctly because the
    ruler now sits at y=0 instead of the bottom of the plot rect
    (PR #140).
  - **Bold and font sizes from `<c:txPr>` / `<a:defRPr>`**: chart
    title, both axis tick labels, series-level `<c:dLbls>`
    defaults (size 1200/1400 = 12 / 14 pt), and per-idx `<c:dLbl>`
    rich text now honor `b="1"` and `sz="..."` (PR #140).
  - **Axis line styling**: `<c:catAx | valAx><c:spPr><a:ln>`
    resolved color and width are applied to the axis line stroke
    (sample-26's 5 pt 50 % gray timeline ruler now renders as
    intended) (PR #141).
  - **Auto-derived axis range snaps to nice round values**: when
    `<c:scaling><c:min/max>` aren't set, we expand both ends to a
    multiple of `niceStep`. Sample-26 X-axis now spans
    2018/2/19 .. 2018/10/27 in 50-day steps, matching Excel
    (PR #141).
  - **Tick marks honor `<c:majorTickMark>` / `<c:minorTickMark>`**:
    the XLSX adapter was hard-coding `'cross'`; replaced with the
    parsed value (default `'out'` per ECMA-376 §21.2.2.49). Scatter
    renderer now actually calls `drawAxisTick` at every major tick
    on both axes; tick stroke inherits the axis line color and
    width (PR #142).
- **XLSX cell font** (`packages/xlsx`):
  - Calibri-styled cells fell back to system Arial / Helvetica on
    macOS / Linux, which is ~10–15 % wider per character at every
    weight × size — visible on `demo/sample-1` where the B2 title
    overflowed past column F instead of stopping inside column E.
    Add an opt-in `useGoogleFonts` to `XlsxWorkbook.load` (and
    forwarded from `XlsxViewer`'s constructor option) that loads
    [Carlito](https://fonts.google.com/specimen/Carlito) and
    [Caladea](https://fonts.google.com/specimen/Caladea) — Google's
    metric-compatible substitutes for Calibri and Cambria. With the
    substitutes loaded, advance widths match Excel and column
    layout shows the title fitting inside the same cells Excel
    does. Default off — zero third-party requests until the host
    opts in (PR #143).

The unified `ChartModel` and `ChartSeries` gained matching optional
fields. PPTX charts continue rendering unchanged — the PPTX parser
will pick up the same fields in a follow-up release.

## 0.18.2 — 2026-04-27

Patch release. Sparkline visual polish.

- **Core sparkline** (`packages/core/src/sparkline/renderer.ts`):
  - Vertical padding inside the cell switched from a 2 px cap to a
    proportional 20 % of the cell height (with a 2 px floor). The peak
    / trough of the line and high / low marker dots no longer overlap
    the row separators, and the breathing room stays consistent across
    zoom levels.

## 0.18.1 — 2026-04-27

Patch release. One sparkline correctness fix.

- **Core sparkline** (`packages/core/src/sparkline/renderer.ts`):
  - `computeFlagged` now marks **every** point tied for the high or low
    value, not just the first occurrence. Excel does the same. Visible
    on `private/sample-7.xlsx` Q10 (3 non-zero leading values + 9 zeros
    under `low="1"`): all 9 zero points are now dotted. Other
    highlights (`first` / `last` / `negative`) are unchanged — only
    `high` / `low` had the tied-value case.

## 0.18.0 — 2026-04-27

Minor release. Excel scatter / bubble charts gain a spec-faithful set of
features so Gantt-style "Project Timeline" templates render against the
reference. Sparkline release reused — no docx/pptx behavioral changes.

- **PPTX engine** (`packages/xlsx`, `packages/core`):
  - Per-point `<c:dPt>` overrides (color, marker shape / size / fill /
    line) — ECMA-376 §21.2.2.39.
  - `<c:marker>` symbol / size resolution with all 10 ECMA shapes
    (circle / square / diamond / triangle / x / plus / star / dot /
    dash / picture). `picture` falls back to circle pending image-marker
    resolution.
  - `<c:dLbl>` per-point custom data labels (§21.2.2.45) with rich-text
    flattening and `<a:fld type="CELLRANGE">` substitution from the
    series' `<c15:datalabelsRange>` cache. Position (`l`/`r`/`t`/`b`/
    `ctr`/`outEnd`) is honored.
  - `<c:errBars>` (§21.2.2.20) X / Y direction with all five
    `errValType` modes — `cust` (cell-range), `fixedVal`, `stdErr`,
    `stdDev`, `percentage`. Cust values can be signed (Vertex42 Gantt
    uses negative minus values to flip stems toward the X-axis).
    Dashed strokes and end caps via `<a:prstDash>` / `<c:noEndCap>`.
  - `<c:title><c:layout>` and `<c:plotArea><c:layout>` manual layout
    (§21.2.2.27) — when present, used directly for absolute placement.
  - Scatter's dual `<c:valAx>` blocks are now disambiguated by
    `<c:axPos>` so X-axis (`b`/`t`) and Y-axis (`l`/`r`) settings end
    up in their respective slots. `<c:scaling><c:min/max>` and
    `<c:numFmt>` are picked up per axis. `<c:delete val="1"/>` on
    either axis hides it correctly.
  - `formatChartValWithCode` recognises date format codes (m/d/y/h/s
    outside quotes) and routes through a new `formatExcelDate` so
    scatter X-axis tick labels for date series come out as
    `2018/4/12` instead of raw serial numbers.

The unified `ChartModel` / `ChartSeries` gained the corresponding
optional fields. PPTX charts continue rendering unchanged — the PPTX
parser hasn't been updated to populate them yet (follow-up).

## 0.17.0 — 2026-04-27

Minor release. Handwritten ink strokes now render via PowerPoint's
rasterized fallback, plus rendering accuracy fixes for the PowerPoint
engine.

- **PPTX engine** (`packages/pptx`):
  - `mc:AlternateContent` now walks `mc:Fallback` when `mc:Choice`
    produces no output (previously Choice was always taken and Fallback
    silently discarded). PowerPoint embeds ink / handwriting as
    `p:contentPart` (InkML) inside Choice with a rasterized `p:pic`
    inside Fallback; this restores those strokes.
  - When the Choice subtree is an ink `p:contentPart`, the fallback PNG
    is rendered at its natural pixel size centered in the bounding box
    rather than always stretched. Empty / single-tap strokes (whose
    fallback PNG is only a few pixels) no longer blow up into blocky
    artifacts. Visible strokes are unaffected.
  - Fix preset-shape arc visual-to-parametric angle conversion for
    non-square shape boxes (ECMA-376 §20.1.9.18 `<a:arcTo>`). The
    path-executor was using canvas-scaled radii where path-local radii
    were required, skewing every arc segment when `sx ≠ sy`. Visible
    on `cloudCallout` placed in a landscape box, where the inner cloud
    detail arcs were misaligned even though the outline looked plausible.
  - `PptxViewer` wrapper sets `vertical-align: top` so the inline-block
    line-box descender (~6 px on default font metrics) no longer leaks
    the host container's background through below the canvas.
- **VS Code extension** (`packages/vscode-extension`):
  - Downsize `icon.png` to 512×512 to match the practical Marketplace
    icon range. No functional change.

## 0.16.1 — 2026-04-26

Patch release. Project icon refresh.

- **Project icon**: replace `docs/images/icon.png` with a refreshed master
  and resync `packages/vscode-extension/icon.png` from it. README and the
  VS Code Marketplace listing now show the updated artwork.

## 0.16.0 — 2026-04-26

Minor release. Audio / video–embedded files now open in the VS Code
extension and play back interactively.

- **VS Code extension** (`packages/vscode-extension`):
  - Replace the `Array.from(bytes)` + `webview.postMessage` data path with
    `webview.asWebviewUri()` + `fetch().arrayBuffer()` in the webview. The
    previous IPC route serialized file bytes as a JSON number array, which
    hung the spinner indefinitely on media-embedded pptx (50–200 MB) and,
    after a stop-gap that sent `Uint8Array` directly, returned zero-byte
    buffers (`Could not find EOCD` for every file) because VS Code's
    webview `postMessage` does not reliably structured-clone typed arrays.
    Same approach the bundled PDF viewer uses; native binary path, no IPC
    size or type cliff.
  - Switch the scroll-stack pptx renderer from `PptxPresentation.renderSlide`
    to `presentSlide` so embedded audio / video become clickable with a
    canvas-native play / pause / progress bar.
- **PPTX engine** (`packages/pptx`):
  - `presentSlide` now forwards `opts.onTextRun` to its inner `renderSlide`
    call so the transparent text-selection layer keeps working when
    interactive playback is enabled. The same bug existed when calling
    `PptxViewer` with both `enableMediaPlayback: true` and
    `enableTextSelection: true`; fixed at the engine level so both paths
    benefit.
  - `createPresentationHandle` now skips its `requestAnimationFrame` loop
    and pointer wiring for slides without media, so a 50-slide deck no
    longer spawns 50 idle animation loops.

## 0.15.2 — 2026-04-26

Patch release. Project icon refresh.

- **Project icon**:
  - Adopt a new high-resolution master at `docs/images/icon.png` (2048×2048)
    and reference it from the root README.
  - **VS Code extension** (`packages/vscode-extension`):
    - Replace the previous 128×128 Marketplace icon with the new master so the
      Marketplace listing renders crisply on retina displays.
    - Show the icon at the top of the extension README (via the GitHub raw
      URL — Marketplace ignores relative image paths).
    - Add a `cp ../../docs/images/icon.png ./icon.png` step to
      `vscode:prepublish` so the bundled `.vsix` icon is always re-synced from
      the master at publish time and never drifts.

## 0.15.1 — 2026-04-26

Patch release. Mobile UX fix for the XLSX viewer plus Storybook tidy-up.

- **XLSX viewer** (`packages/xlsx`):
  - Distinguish tap from swipe on touch / pen input. `pointerdown` no longer
    commits a cell selection for non-mouse pointers; the gesture is buffered
    and only commits on `pointerup` if the pointer stayed within an 8 px slop.
    A swipe to scroll on a phone or tablet now leaves the selected cell
    alone. Mouse input is unchanged so drag-to-extend keeps working.
- **Storybook**:
  - Drop the `Selectable — file upload` / `Selectable — sample-1.xlsx`
    stories. The public demo already exercises cell selection, so the stories
    were redundant.

## 0.15.0 — 2026-04-25

VS Code extension polish + selection overlay accuracy fix. No new format
support compared to 0.14.1; library packages are bumped to 0.15.0 so the
tag-driven CI keeps the npm versions in sync with the VS Code Marketplace
release.

- **VS Code extension** (`packages/vscode-extension`):
  - Add Marketplace icon (`icon.png`, 128×128) and wire it up via `package.json#icon`.
  - Shorten `displayName` from `Office Viewer — DOCX, XLSX, PPTX` to `Office Viewer`; supported formats remain in the description and feature list.
  - Replace the plain text loading status with a CSS-only spinner (#107).
  - Center the loading spinner and error status on the viewport.
  - Open documents in the currently focused column instead of forcing a split (#114).
- **Viewer / selection overlay** (`packages/docx`, `packages/pptx`, VS Code webview):
  - Carry the canvas `ctx.font` shorthand (font-family / weight / style) through `TextRunInfo` / `DocxTextRunInfo` and apply it on the transparent selection `<span>` so its width tracks the drawn glyphs. Previously the overlay relied on a fallback font, which drifted at the trailing edge of European text. Kerning / ligatures are intentionally left at the browser default to match canvas behavior.
- **Docs**:
  - Add a forward-looking note explaining the dual-layer (canvas + transparent DOM) selection architecture as a deliberate stop-gap, with a reference to the WICG `html-in-canvas` `drawElement` API as the planned unified replacement.
  - VS Code extension README: 3-column screenshot table for the Marketplace listing.
  - Standardize format ordering across READMEs as DOCX → XLSX → PPTX.
  - Add Marketplace badges to the root README.

## 0.14.1 — 2026-04-25

VS Code Marketplace metadata fix. The Marketplace `vsce publish` of 0.14.0
failed because the extension `name` (`ooxml-viewer`) collided with an existing
listing. This release renames the extension and broadens the displayName so
that users searching the Marketplace for "Office", "XLSX", "DOCX", or "PPTX"
discover it.

- **Rename** (`packages/vscode-extension`):
  - `name`: `ooxml-viewer` → `office-open-xml-viewer`
  - `displayName`: `OOXML Viewer` → `Office Viewer — XLSX, DOCX, PPTX`
  - `description`: emphasizes Office file support and the local-only privacy
    posture for Marketplace searchers.
- Library packages (`@silurus/ooxml{,-pptx,-xlsx,-docx,-core}`) are bumped to
  0.14.1 to keep tag-driven CI in sync; **no code changes for the libraries.**

## 0.14.0 — 2026-04-25

VS Code extension UX overhaul. The `.docx` and `.pptx` editors switch from a
prev/next pager to a **continuous scroll-stack** that renders every page or
slide at once with a transparent text layer (PDF.js style). The Webview chrome
now follows the active VS Code theme (light / dark / high-contrast) via
`--vscode-editor-background` and `--vscode-foreground`. The Marketplace README
gains screenshots and a privacy statement asserting zero network access.

### vscode-extension

- **Scroll-stack viewer** (`packages/vscode-extension`) — replaces the
  page-by-page navigation for docx/pptx. Every page/slide is rendered
  vertically with its own transparent text layer; selection and copy work
  across the whole document.
- **Theme-aware backgrounds** — body/foreground driven by VS Code CSS
  variables; the chrome around documents follows the active theme without
  hardcoded fallbacks.
- **CSP + handshake** — workers accept a `data:`-URL wasm asset (decoded
  inside the worker) so the Webview CSP can stay strict; the editor waits for
  a `webview-ready` ping before posting the file payload, fixing an init
  ordering race.
- **Marketplace README** — adds screenshots (absolute raw URLs so they render
  on the Marketplace page), a "Privacy & Security" section, and reflects the
  scroll-view UX.

### tooling

- **pptx wasm script** (`packages/pptx`) — switch to `wasm-pack build
  --out-dir`, matching xlsx/docx, so the generated `pptx_parser.d.ts` is
  written into `src/wasm/`. Resolves the CI `Build library packages` failure
  where per-package `tsc --build` errored on `worker.ts` with TS7016.
- `.gitignore`: exclude `*.vsix` build output.

## 0.13.0 — 2026-04-25

UX and tooling release. The core viewer packages gain **text and cell
selection** (PDF.js-style transparent overlay so the browser's native
selection/copy work on top of Canvas). Two new companion packages ship
alongside: a **VS Code extension** (`ooxml-viewer`) that registers custom
editors for `.xlsx` / `.docx` / `.pptx`, and a **Rust MCP server**
(`ooxml-mcp-server`) that exposes the parsers as structured tools for AI
agents. No rendering-fidelity changes.

### viewer UX

- **Text selection overlay (pptx/docx/xlsx)** — each viewer now emits an
  `onTextRun` stream from the renderer and mounts an absolute-positioned
  `<span>` per text run above the canvas with `color: transparent`. The
  browser's native selection, copy, and `::selection` styling all work
  against the overlay, so users can select, Ctrl+C copy, or drag text
  exactly as they would in a DOM-rendered document. pptx handles rotated
  and vertical text via `transform: rotate(...)` on the overlay spans.
- **xlsx cell selection** (`packages/xlsx`):
  - `getCellAt(clientX, clientY)` on `XlsxViewer` hit-tests canvas
    coordinates to row/col addresses (respects merged cells and freeze
    panes).
  - Four selection modes: single cell, range, row (click row header),
    column (click col header), all (corner click). Drag to extend.
    Shift+click extends from the current anchor.
  - `Ctrl+C` copies the selected range as tab-separated text (TSV) to the
    clipboard, mode-aware (full row → entire row; range → block).
  - `onSelectionChange` callback on `XlsxViewerOptions`; `selection`
    getter on the viewer. New exports: `CellAddress`, `CellRange`,
    `SelectionMode`, `TextRunInfo`.
  - Selection overlay clamps to the header/freeze-pane boundaries so the
    highlight doesn't bleed over the sticky row/column bands.

### New package: VS Code extension (`packages/vscode-extension`)

- Registers `CustomEditorProvider` for `.xlsx`, `.docx`, and `.pptx`, so
  double-clicking an Office file in the VS Code explorer opens it in the
  same Canvas viewer used by the Storybook demo.
- Webview bundles the existing `XlsxViewer` / `DocxViewer` / `PptxViewer`
  classes; selection events can be relayed to the extension host via
  `acquireVsCodeApi().postMessage()`.

### New package: Rust MCP server (`packages/mcp-server`)

- Exposes the existing xlsx/docx/pptx parsers as an MCP server so agents
  (Claude, Copilot, Codex, …) can query OOXML files without shelling out
  to `unzip` + ad-hoc Python. Structured tools include
  `xlsx_get_cell_range`, `xlsx_get_formulas`, `docx_get_structure`,
  `docx_get_tables`, `pptx_get_slide_structure`, and format-specific
  search helpers.
- Built natively from the same Rust crates (the `rlib` output of
  `packages/{xlsx,docx,pptx}/parser`), so the parser logic is shared
  with the browser build one-to-one.

## 0.12.0 — 2026-04-25

xlsx fidelity release focused on sample-1 ("Holiday shopping budget") and
sample-10 ("Calendar"): static pivot/table **slicers** now render from the
Office 2010 extension, **chart data labels** honor per-series `txPr`
(white-on-bar) and the `<c:dLblPos>` / `<c:numFmt>` / `<c:gapWidth>` /
`<c:overlap>` chart attributes, and several conditional-formatting / text
layout fixes land for the calendar sample.

### xlsx

- **Static slicers** (Office 2010 extension `x14:slicerList`, §A.5): parse
  `xl/slicers*.xml` + `slicerCaches/` and render the slicer button array
  with its header and theme-resolved accent fill. Slicers for pivot and
  table sources both lay out correctly; "in-filter" vs "out-of-filter"
  button colors come from the slicerStyle dxfs.
- **Chart bar gap + overlap** (§21.2.2.13 `c:gapWidth`, §21.2.2.25
  `c:overlap`): bar cluster geometry now uses the spec formula
  `clusterWidth = barW · (1 + (N-1)·(1-overlap/100) + gapWidth/100)` so
  paired bars in a two-series chart show the expected gap between
  category clusters instead of flush-packed bars.
- **Chart data-label position and number formats** (§21.2.2.16
  `c:dLblPos`, §21.2.2.21 / .35 / .37): value-axis tick labels honor
  `<c:valAx><c:numFmt>`, data labels honor `<c:dLbls><c:numFmt>` with a
  per-series `<c:val><c:numRef><c:formatCode>` fallback, and labels
  render at the requested position (`inBase` / `inEnd` / `ctr` /
  `outEnd`) with collision-safe placement on horizontal bars.
- **Per-series data-label font color** (§21.2.2.47 `c:ser/c:dLbls`):
  Excel frequently writes the label `txPr` (including `schemeClr
  val="bg1"` → white) on each series rather than on the chart-level
  `<c:dLbls>`. The parser now falls back to the first series's dLbls
  when the chart-level block omits the color, fixing white-on-bar
  labels.
- **Horizontal bar series ordering** (§21.2.2.28 `c:order`,
  §21.2.2.40 `c:delete`): series are sorted by their declared order
  and the visual stack is reversed for horizontal bars so the first
  series appears on top (matches Excel). `<c:catAx><c:delete val="1"/>`
  and `<c:valAx><c:delete>` hide the corresponding axis band, freeing
  padding for the chart itself.
- **Pie/doughnut, radar, waterfall data-label formats**: the same
  `valAxisFormatCode` / `dataLabelFormatCode` plumbing flows through
  non-bar renderers, so value labels on those types pick up the file's
  Excel number-format code (e.g. `¥#,##0.00`).
- **Transparent chart space + theme-palette series colors**
  (§21.2.2.39 `c:chartSpace/c:spPr`): `<a:noFill>` on the chart space
  keeps the underlying cell grid visible behind the chart (Excel's
  default). Series `<c:spPr>` with `<a:schemeClr val="accent1"/>` etc.
  now resolves against the file theme instead of falling through to
  the renderer's built-in palette.
- **Legend manual layout** (§21.2.2.31 `c:legend/c:manualLayout`):
  absolute `x`/`y`/`w`/`h` placement fractions override the default
  side-of-plot legend rectangle while `legendPos` still chooses which
  side of the plot gets the reserved band.
- **dxf numFmt override from conditional formatting** (§18.3.1.10
  `dxf/numFmt`): `cellIs` / `top10` / `aboveAverage` etc. CF rules that
  point to a dxf with a `<numFmt>` now apply that format code when the
  rule matches, not just the fill and font overrides.
- **dxf patternType=none as explicit fill clear**: treats `<patternFill
  patternType="none"/>` inside a dxf as an explicit override that
  unsets the base cell fill, not as "inherit base fill". Matches Excel
  UI where the CF explicitly removes the background.
- **4th format-section (text) honored** (§18.8.30, `;;;` idiom):
  `#,##0;[Red](#,##0);0;@` now applies the fourth section to text-typed
  cells; a `;;;` code correctly hides both numeric *and* text cells.
- **`notContainsBlanks` conditional formatting** (§18.18.15
  `ST_CfType`): the opposite of `containsBlanks`; rules of this type
  now paint non-empty cells instead of silently skipping all cells.
- **`<xdr:grpSp>` custom geometry** (§20.5.2.17): group-shape children
  with `<a:custGeom>` inherit the group's frame transform, so grouped
  freeform icons draw at the correct position and scale.
- **Japanese calendar date format `ge.m.d`** (§18.8.30): era-prefixed
  numeric dates (`R7.4.25`) render alongside the existing era name /
  era year / weekday codes landed in 0.10.0.
- **Image in grouped anchor** (`<xdr:grpSp>` + `<xdr:pic>`): pictures
  nested inside a group anchor no longer drop; the group transform is
  applied to the embedded image frame before rendering.
- **CJK wrap on wrapText cells**: break opportunities between Kanji /
  Hiragana / Katakana characters are recognized when `wrapText="1"`
  is set, matching Excel's line-break behavior for Japanese text.
- **CF over empty cells**: rules that previously required a cached
  `<v>` now also evaluate empty cells against the `containsBlanks` /
  `notContainsBlanks` / text operators.
- **Scroll-flicker fix**: the virtual-scroll frame awaits the next
  animation tick before clearing the canvas, eliminating the flash
  of blank cells during fast scroll.
- **`ShapeGeom::Image` JSON field**: serialized as `dataUrl` (camelCase)
  to match the rest of the parser's JSON surface; fixes shape-image
  rendering in downstream renderers that weren't converting the
  snake_case variant.

## 0.11.0 — 2026-04-22

xlsx fidelity release focused on sample-9 ("Gift budget and tracker"):
stacked combo charts keep their stacking, chart series honor theme
accent colors, custom `<tableStyle>` elements actually style their
cells, and `cellIs` conditional-formatting rules match text operands.

### xlsx

- **Stacked combo charts** (§21.2.2.17): locking `grouping` once a
  non-line series sets it prevents a trailing `lineChart grouping=
  "standard"` from overwriting the bar's `stacked` / `percentStacked`,
  so bar+line combos keep stacked bars.
- **Chart series `<a:schemeClr>` resolution** (§21.2.2.35 `c:spPr`):
  series colors declared as `accent1`..`accent6` / `dk*` / `lt*` are
  resolved against the file's theme color table instead of falling
  back to palette defaults.
- **Custom `<tableStyle>` elements** (§18.8.40): parse `wholeTable`
  and `headerRow` dxf indices from `xl/styles.xml/tableStyles`, then
  overlay the resolved dxf fill, font color, and horizontal / vertical
  borders on top of cells. Built-in style names keep the existing
  accent-based renderer unchanged. `Border` gains `horizontal` /
  `vertical` to carry the inner-rule edges emitted only by tableStyle
  dxfs.
- **Text operands in `cellIs` CF rules** (§18.18.15 `ST_CfOperator`):
  `cellIs` previously only evaluated numeric cells, so text rules like
  `equal "Birthdays"` silently skipped every non-numeric row. Now
  parses each `<formula>` as a quoted string literal or number, and
  compares case-insensitively for equal / notEqual / containsText /
  notContains / beginsWith / endsWith / between / notBetween.

## 0.10.0 — 2026-04-22

xlsx number-format and volatile-function release. Cells with `TODAY()` /
`NOW()` formulas now show today's date at render time instead of the
cached `<v>` from when the file was last saved, and the format-code
renderer gains Japanese weekday / imperial era support plus several
internationally important codes (elapsed time, literal preservation,
scientific notation).

### xlsx

- **Volatile formula recompute** (§18.3.1.40): the parser now carries
  each cell's `<f>` text, and the renderer detects `TODAY()` / `NOW()`
  and substitutes the live serial before formatting. Dates no longer
  appear frozen to the file's last-save date.
- **Japanese weekday format codes** (§18.8.30): `aaa` → 水, `aaaa` →
  水曜日. Detected as date formats even without a `y`/`d` specifier.
- **Japanese imperial era format codes** (§18.8.30): `g` / `gg` / `ggg`
  render the era name (R / 令 / 令和) and `e` / `ee` / `r` / `rr` render
  the era year. Era table covers Meiji through Reiwa; no runtime
  dependency added.
- **Elapsed-time brackets** `[h]` / `[m]` / `[s]` (§18.8.30): render the
  full duration instead of wrapping at 24h / 60m / 60s, so a 54-hour
  value formatted `[h]:mm` reads `54:00`.
- **Literal text preservation in number formats**: quoted strings
  (`"$"#,##0.00`) and backslash-escaped characters (`\$#,##0`), as well
  as non-placeholder currency glyphs like `¥` / `€`, are now kept around
  the formatted number instead of being stripped.
- **Scientific notation** `0.00E+00` / `0.00E-00`: honors the exponent
  sign placeholder and pads the exponent to at least two digits.

## 0.9.0 — 2026-04-22

Focused xlsx release: conditional formatting now evaluates formula-based
rules, resolves defined names, overlays `<dxf>` borders per edge, and
honors Excel's `x14:dataBar@gradient="0"` for solid bars. The CF formula
evaluator is broadened to cover the functions most commonly used in
`expression` rules.

### xlsx

- **Conditional formatting — `expression` rules** (§18.3.1.10): the
  formula is tokenized, references are shifted by the sqref anchor, and
  the AST is walked to a boolean. `stopIfTrue` and rule priority are
  honored so later rules can't mask earlier hits.
- **Defined-name resolution** (§18.2.5): sheet-scoped names used inside
  CF expressions (e.g. `task_start`, `today`) are resolved by inlining
  the formula and shifting embedded relative refs from A1.
- **CF `<dxf>` borders** (§18.8.17): per-edge overlay — a CF rule can
  draw a red left/right stripe without erasing the cell's existing
  top/bottom border.
- **Data-bar gradient flag**: `x14:dataBar@gradient="0"` (living in a
  separate worksheet-level `<extLst>` linked by GUID) now produces a
  solid fill. Previously bars always rendered with a gradient.
- **Data-bar / color-scale theme colors**: `<color theme="…" tint="…">`
  inside `<dataBar>`/`<colorScale>` is now resolved through the workbook
  theme (was srgb/indexed only).
- **`sheetView showGridLines`** (§18.3.1.83): when unchecked in Excel's
  View tab, the default `#d0d0d0` grid lines are no longer drawn.
- **Formula evaluator broadening** (for CF `expression` rules): `A1:B5`
  ranges; `&` concatenation; IFERROR/IFS; type checks (ISTEXT, ISERROR,
  ISNA, …); math (TRUNC, CEILING, FLOOR, MOD, POWER, SQRT, SIGN, EXP,
  LN, LOG10); aggregates (AVERAGE, COUNT/COUNTA/COUNTBLANK, COUNTIF,
  SUMIF, AVERAGEIF with operator-prefixed criteria); text (LEN, LEFT,
  RIGHT, MID, UPPER, LOWER, TRIM, EXACT, FIND, SEARCH, CONCATENATE, T,
  N, VALUE); ROW/COLUMN; date (TODAY, NOW, DATE, YEAR, MONTH, DAY,
  WEEKDAY, with the 1900 leap-year serial compensation).

## 0.8.1 — 2026-04-21

### Infrastructure

- **Demo URL changed to `https://ooxml.silurus.dev`** — custom domain updated
  from `demo.silurus.dev` to `ooxml.silurus.dev` for scalability across future libraries.

## 0.8.0 — 2026-04-21

### Infrastructure

- **Demo URL changed to `https://demo.silurus.dev`** — GitHub Pages now served
  from a custom domain. README and npm `homepage` field updated accordingly.
- Storybook build base path simplified to `/` (was `/office-open-xml-viewer/`
  on CI); `CNAME` file is now written into the artifact on every deploy.

## 0.7.0 — 2026-04-21

Quality pass across pptx shape rendering and chart legends — no new
feature categories, but several existing ✅ features now match the
Office output more faithfully.

### pptx

- **`cxnSp` connectors honor `<p:style><a:lnRef idx="N">`** as a stroke
  fallback (#74). Previously a connector that only declared
  `headEnd` / `tailEnd` on `<a:ln>` (no `solidFill`) rendered invisible;
  the style-level stroke now fills in color and width.
- **`<p:style><a:lnRef>` stroke width resolves from the theme's
  `fmtScheme > lnStyleLst`** for both `<p:cxnSp>` (#74) and `<p:sp>`
  (#76). The previous hard-coded 9525 EMU (0.75 pt) under-weighted
  every idx ≥ 2 stroke — idx=2 is 19050 EMU (1.5 pt) and idx=3 is
  25400 EMU (2 pt) in the Office default theme. Brackets, braces, and
  arcs that inherited the style line now render at the thickness
  PowerPoint shows.
- **`<a:tint>` mixes in linear sRGB** (IEC 61966-2-1) rather than
  straight sRGB (#74). Sampling the PDF export of the reference
  SmartArt arrow (#156082 + tint=60000) yields ~#D1D6DB, which the
  linear-sRGB lerp now reproduces pixel-for-pixel.
- **`bentConnector{2-5}` / `curvedConnector{2-5}` routed through the
  ECMA-376 preset path evaluator** (#74), and `getConnectorAnchors()`
  walks the preset cmd list so arrow heads sit on the true tangent
  angle instead of the bounding-box diagonal.
- **`rtTriangle` prstGeom** (right-angle at bottom-left) gained a
  proper path (#74); previously fell back to `rect`.
- **`adj5`–`adj8` threaded through parser → renderer → preset
  evaluator** (#74) for callouts whose gdLst references them
  (e.g. `accentBorderCallout3`).

### charts

- **`c:legendPos` and marker visibility** now drive legend placement
  and series point rendering across the chart families (#72); radar
  charts also honor the value-axis scale instead of defaulting to
  `0–max`.

### xlsx

- **Data bar conditional formatting** renders with the Excel 2010+
  gradient fill instead of the flat solid color (#73), matching the
  in-cell gradient Excel draws.

### Docs

- README screenshots refreshed for the release.
- CLAUDE.md codifies two workflow rules: squash merges to `main` are
  forbidden (use `--merge` or `--rebase`), and the release process
  (README screenshots + support table + CHANGELOG + version bump)
  is documented as a single PR procedure.

## 0.6.0 — 2026-04-21

### docx

Layout improvements driven by cross-referencing Word's PDF export of
demo/sample-1 with our paginator / line-layout output. Unless noted, the
work lands as strict ECMA-376 reading of the relevant sections — empirical
tolerance knobs were deliberately avoided per the project's spec-first
rule.

- **Line spacing, explicit vs inherited (ECMA-376 §17.6.5 + §17.3.1.33).**
  `line_spacing_explicit` now flows through the style cascade. A paragraph
  whose `w:spacing/@w:line` is inherited only from docDefault snaps to one
  grid pitch per line in a `w:docGrid`-enabled section; a paragraph that
  sets `w:line` on its own pPr or a named style multiplies against the
  pitch. Fixes body labels like ESSAY / BY THE EDITORS advancing at
  `pitch × 1.15` instead of the `pitch` Word uses.
- **Paragraph margin collapsing.** The gap between two paragraphs is now
  `max(prev.spaceAfter, this.spaceBefore)` rather than the sum (CSS-style
  collapsing margins). Matches Word's observed 18 pt gap between
  `after=360` → `before=240` paragraphs.
- **spaceAfter may overflow the bottom margin.** A paragraph fits when
  `y + (h − spaceAfter) ≤ contentH`; the trailing whitespace is suppressed
  at page boundaries. Lets a closing paragraph with a large `after` land
  flush against the bottom margin.
- **Knuth-Plass-style shrink tolerance on wrap-fit.** ECMA-376 doesn't
  prescribe a line-breaking algorithm; we adopt the standard typographic
  policy used by TeX / InDesign / Word — each inter-word space may
  compress by up to 25 % of its natural width when testing fit. Absorbs
  the ~0.1–0.3 px/glyph advance difference between Chromium's canvas
  and Word's internal text layout, so long paragraphs wrap like Word's.
- **Implicit `w:keepNext` on heading paragraphs (w:outlineLvl 0–8).** Word's
  built-in Heading 1–9 styles carry an implicit keepNext even when
  styles.xml omits it; parser now sets `keep_next=true` when a paragraph's
  effective style declares `w:outlineLvl`.
- **Table style `w:pPr` cascade (§17.7.6).** A table's `w:tblStyle` now
  contributes its paragraph formatting to every cell paragraph, resolved
  between docDefault and the paragraph's own style. For the default
  "Table Grid" style (`line=240 auto`, `after=0`), this tightens cell
  line spacing from ~28 pt to ~18 pt per line, matching Word.
- **docGrid per-grid-line computation (§17.6.5).** Parsing
  `w:docGrid/@w:type` and `@w:linePitch` on the section now feeds into
  the line-box formula. Headings authored with oversized `lineRule="auto"`
  values (e.g. `line="1040"` on a 56 pt title) no longer blow up into
  ~300 pt tall lines — they snap to the section's grid pitch times the
  multiplier.
- **Inter-word compression on justified lines.** When canvas measurement
  forces a line slightly over `availW`, the final render compresses
  inter-word spaces (capped at ~¼ of the line's ascent) instead of
  overflowing the right margin.

### Stories / samples

- xlsx viewer: active sheet tab is now visually smaller than inactive
  tabs, which matches the project's layout preference.
- pptx interactive playback: media play / pause badge style unified; the
  story now explicitly opts into `presentSlide` so static rendering and
  playback paths share identical chrome.

### Known limitation

- Word chains `w:keepNext` transitively through "heading cluster"
  paragraphs (kicker label → title) that are not themselves marked with
  `w:keepNext` or `w:outlineLvl`. ECMA-376 §17.3.1.15 defines keepNext as
  1-hop only, so we follow the spec and accept that a kicker paragraph
  can land at the bottom of page N while the matching title heads page
  N+1 in layouts like demo/sample-1 page 3's "FIELD NOTES · CHAPTER THREE".

## 0.5.0 — 2026-04-21

### xlsx

- **Pattern fills (ECMA-376 §18.8.20).** `gray125` and hatch patterns
  (`darkGrid`, `lightGrid`, `darkHorizontal`, `lightHorizontal`, etc.) now
  render as a blend of the cell's `fgColor` and `bgColor`, and the hatch
  varieties draw a repeating `CanvasPattern` tile instead of a flat blended
  color.
- **Gradient fills (§18.8.24).** Parse `<gradientFill>` (linear `degree` +
  path-style bounding box) and render via `createLinearGradient` /
  `createRadialGradient` with multi-stop color interpolation.
- **Comment indicators (§18.7.3).** Commented cells get a small red triangle
  in the top-right corner to mirror Excel's visual cue. Parsed from
  `xl/comments*.xml` and exposed as `Worksheet.commentRefs`.

### docx

- **Page margins respected in pagination.** The paginator's per-paragraph
  height estimator now builds the same `WrapLayoutCtx` as the renderer when
  anchor-image floats are active, so float-aware line wrapping and
  estimation agree. Pages whose content wraps around floats no longer
  overshoot or undershoot the bottom margin.
- **Line-box metrics and vertical centering (§17.3.1.33).** Replace
  per-character `actualBoundingBoxAscent` with font-metric
  `fontBoundingBoxAscent` / `fontBoundingBoxDescent`, so every line in a
  paragraph — and every paragraph that shares a font/size — sits on a
  consistent baseline. `lineBoxHeight` now reads: `auto` = natural × value,
  `exact` = pt × scale, `atLeast` = max(natural, pt × scale). Glyphs are
  centered within the line box (extra spacing split above and below),
  fixing text that previously rendered top-aligned inside wide auto-spaced
  paragraphs.

## 0.4.0 — 2026-04-21

### pptx

- **Audio/video playback.** `PptxPresentation.presentSlide(canvas, index, opts?)`
  returns a disposable `PresentationHandle` that layers the current video
  frame and self-drawn play/pause + seek chrome on top of the statically
  rendered slide. Click on a media element to toggle playback; drag the
  progress handle to scrub. Audio gets a capsule-shaped pill with time on
  the left and a thin seekable bar on the right. `renderSlide` stays pure
  and stateless.
- **Lazy media extraction.** The parse output no longer inlines poster images
  as base64 data URLs; `PptxPresentation.getMedia(path)` fetches bytes on
  demand via a new `extract_media` WASM export. Sample decks with 200 MB
  video now have a <1 KB parse JSON instead of a 16 MB one.
- **Charts, spec-faithful.**
  - Chart space vs. plot area fill distinguished (`<c:chartSpace><c:spPr>`
    separate from `<c:plotArea><c:spPr>`). Transparent outer chart lets the
    slide background show through.
  - Legend visibility driven by `<c:legend>` presence.
  - `<c:crossBetween>` honored (0.5-step category padding for "between").
  - Value-axis line + `majorTickMark` drawn.
  - Title / axis / data-label sizes come from XML `<c:txPr>` `sz` in hpt,
    scaled via `ptToPx = 12700 × slideScale` so fonts track the viewport.
  - Line width and marker radius also scale by pt-per-px.
- **Text rendering.**
  - Line-height maximum is computed from actual run sizes, not placeholder
    `defRPr sz="30000"` prompt markers — fixes 24pt text rendering ~260px
    below its anchor in demo/sample-1 slide 8.
  - Bullet size derives from the first run's font size (ECMA-376
    §21.1.2.4.13) instead of the layout default — fixes em-dash bullets
    overlapping text in demo/sample-1 slide 7.
  - **Text overflow no longer clipped** at shape bounds per §20.1.2.3.6.
- SmartArt connector shapes with `cy=0` no longer inflated by the body-text
  auto-height fallback (horizontal timelines now render horizontal).

### docx

- **Pagination properties (ECMA-376 §17.3.1.14 / .15 / .44).** Parse and
  honor `w:keepNext`, `w:keepLines`, `w:widowControl` through the full
  style cascade (docDefaults → style → pPr). `widowControl` defaults to
  true when absent. `keepNext` now causes a page break before the current
  paragraph when the chain of kept-together paragraphs wouldn't fit.
- **Justified / distribute alignment (§17.18.44).** Inter-word whitespace
  is expanded so `<w:jc w:val="both"/>` paragraphs fill the content width;
  `distribute` also stretches the last line. Previously everything outside
  `right`/`center` collapsed to left-aligned — big visual change for docs
  whose docDefaults declare `both`, which includes most Word-authored
  documents.
- **Line spacing (§17.3.1.33).** `lineSpacingMultiplier` now respects the
  pt value on `atLeast` and `exact` rules (previously both collapsed to
  1.2× font). Decorative titles that encode `lineRule="auto"` with very
  large values (~720+) now render with correct line height.
- **Indentation (§17.3.1.12).** Accept logical `start`/`end` aliases in
  addition to `left`/`right` on `<w:ind>`. `hanging` still wins over
  `firstLine` per spec.
- **rFonts theme references (§17.3.2.26 / §20.1.4.1.14).** theme.xml's
  `<a:fontScheme>` is parsed and rFonts `asciiTheme` / `hAnsiTheme` /
  `eastAsiaTheme` refs are resolved against it at run assembly. Direct
  typeface attributes still take precedence per spec.
- **Default paragraph style.** Fall back to the document's `w:default="1"`
  style ID (e.g. `a`, `標準`) instead of the hardcoded literal `Normal`.
  Matters for contextualSpacing grouping on non-English templates.
- **ST_OnOff (§17.3.2.22).** `bool_prop` now recognises `off` — previously
  interpreted as `true`.
- **Footnote / endnote markers (§17.11.16 / §17.11.7).** Render the
  reference number as a superscript marker inline (previously dropped).
  Full page-bottom footnote layout is deferred.
- **Table cell widths (§17.18.87).** `w:type` now defaults to `dxa` when
  absent; non-dxa types fall back to grid allocation.

### Stories / samples

- Interactive pptx sample story auto-disposes the `PresentationHandle` +
  `PptxPresentation` when its root detaches from the DOM. Storybook
  story-swap no longer leaks playing audio.
- CSS spinner overlay (`createCanvasSpinner`) shows while a sample is
  loading. Both the opinionated `buildViewerUI` and the interactive
  `presentSlide` story use the same helper.

### Known follow-up

- Word's auto-rule rendering for very large multipliers (e.g. `line="640"
  lineRule="auto"` on 28pt headings) still diverges from spec — Word
  Desktop and Word Web themselves disagree here, so we stick to the letter
  of the spec instead of empirical tuning.
- Full bottom-of-page footnote layout.
- Tab alignment variants beyond `pos` (center / right / decimal).
- `cstheme` font axis (only `ascii` / `hAnsi` / `eastAsia` resolve today).

## 0.3.0 — 2026-04-20

DOCX shape rendering (solid / gradient fill, lumMod/lumOff, z-order),
anchor image text wrap (Square + TopAndBottom), default paragraph style
fallback. PPTX placeholder image alpha (`a:alphaModFix`) and master
`txStyles` bold/italic inheritance. Shape helpers extracted to
`@silurus/ooxml-core`.

## 0.2.0 and earlier

See git history.
