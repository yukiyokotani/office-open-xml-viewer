# List markers of shape text in Excel

`node controls/xlsx-shape-markers/build.mjs` writes both workbooks. Export each as PDF from Excel.

- `m1-markers.xlsx`: weight and slant of a number marker, margins without a list style, numbers across levels, schemes, alignment, list style, vertical text.
- `m2-rtl-numbers.xlsx`: the visual order of numbers and Latin text in right-to-left paragraphs.
- `p1-numbers.pptx` (`build-pptx.mjs`): the numbers of a list across levels in PowerPoint. Export it from PowerPoint.
