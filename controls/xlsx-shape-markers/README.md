# List markers of shape text in Excel

`node controls/xlsx-shape-markers/build.mjs` writes both workbooks. Export each as PDF from Excel.

- `m1-markers.xlsx`: weight and slant of a number marker, margins without a list style, numbers across levels, schemes, alignment, list style, vertical text.
- `m2-rtl-numbers.xlsx`: the visual order of numbers and Latin text in right-to-left paragraphs.
- `p1-numbers.pptx` (`build-pptx.mjs`): the numbers of a list across levels in PowerPoint. Export it from PowerPoint.
- `p2-schemes.pptx` (`build-schemes.mjs`): every number scheme of DrawingML at 17 values, one box per scheme on four slides. Export it from PowerPoint.
- `p3-scheme-limits.pptx` (`build-scheme-limits.mjs`): the numbers at which the letter schemes begin anew (slide 1), and the East Asian schemes in runs of four languages (slides 2 to 5). Export it from PowerPoint.
- `p4-scheme-rounds.pptx` (`build-scheme-limits.mjs`): the last numbers of each round of the letters. Export it from PowerPoint.
