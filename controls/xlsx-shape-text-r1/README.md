# Controls: text of shapes in Excel

Self-made workbooks, built by `node build.mjs`. Every box carries a blue
caption that states what it asks. Export each with Excel for Windows and
measure.

- `c1-vert-overflow.xlsx`: five 11 pt lines in 40 pt boxes, `vertOverflow`
  not stated / overflow / ellipsis / clip, anchor t / ctr / b. Which lines
  show, whole or cut, and at which baseline?
- `c2-clip-threshold.xlsx`: `clip` at rising heights, first with the default
  bottom inset, then with 20 pt. Does a line need its height inside the inset
  or inside the box, and is a crossing line dropped or cut? Then an ellipse,
  three vertical directions and `spAutoFit` with a stale height.
- `c3-horz-and-crossed.xlsx`: `horzOverflow` with `wrap="none"` and with a
  word that is too long. Then insets that leave no room, vertically and
  horizontally: where does the text start and how is it broken?
- `c4-paragraphs.xlsx`: markers, numbers, hanging indent, tab at `marL`,
  right-to-left, justified and distributed lines, `a:br` sizes, `a:fld`,
  the height of an empty paragraph.
