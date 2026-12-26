---
'@pptx-studio/render-svg': minor
'@pptx-studio/render-dom': minor
'@pptx-studio/model': minor
'@pptx-studio/paint': patch
'@pptx-studio/validate': patch
'@pptx-studio/cli': patch
---

Tables are drawn, and drawn as PowerPoint draws them. `renderSlide`, `mountSlide` and
`pptx-studio render` left them out before.

What you will see in a rendered slide:

- **Size.** A row is as tall as the text in it and never shorter than the file says, and a column is
  no narrower than its cells' margins. As in PowerPoint, the size, the turn and the mirror written
  on the table's frame change nothing.
- **Styles.** A table is in the style its file defines, or in PowerPoint's own of that name where the
  file defines none.
- **Cells.** Each has its fill, the table style's, or none, and its text with its own margins,
  anchor and direction. Merged cells, right-to-left tables, a table's background and its shadow are
  drawn.
- **Borders.** The styles' and the cells' own, with dashes, caps, arrowheads, several rails, inset
  pens, gradients and patterns, and a cell's two diagonals. Where you name a width, each border
  covers the pixels PowerPoint's own export covers.
- **Patterns.** Every pattern fill starts at the slide's corner, whatever it fills, as PowerPoint's
  do. They started at each shape's corner before.
- **Hidden shapes.** One in a group is not drawn, and does not count towards the rectangle its
  group's fill is laid over.

`render-svg`:

- `layoutSheet` and `layoutSlide` take a second argument: the text engine `createTextEngine` makes,
  because a table's rows are as tall as its text. With `null` a table's rows keep the height the
  file gives them.
- `Placed` has `table`: a `PlacedTable` with its column and row edges and a `PlacedCell` for each
  cell that is drawn, or `null`. `tableCellAt` finds the cell under a point.
- `textBlockOf` is now `textBlocksOf`. It gives a list of `PlacedText`: one block for a shape, one
  for each cell of a table. It throws `RENDER_TABLE_TEXT` for a table that was laid out with `null`.
- `TextBlock` has `columnPt`, the column its lines are set in, and `inverseFrameTransform` is new.

`render-dom`: `layerBlocksOf` makes the text layer's blocks from a placed slide, a table's cells in
reading order. A `LayerBlock` can name its `cell`, and `element(cNvPrId, cell)` finds it.

`model`:

- `tableStyleOf(table, styles)` takes the file's own table styles, and a style found there is the one
  the table is drawn in. It knew PowerPoint's 74 only, which was wrong for every table in a style of
  its file's own. The styles are `Document.tableStyles` and on every `Sheet` as `tableStyles`.
- `parseTableStyleList` reads an `a:tblStyleLst`, and an inline style reference has its `style`. A
  list that cannot be read is empty, and `Document.problems` says why, as `MODEL_TABLE_STYLES`.
- In a row that writes fewer cells than the grid has columns, `tableGrid` ends a `gridSpan` at the row's
  last cell, as PowerPoint does. It ran on to the edge of the grid before.
- A flag spelled any way but `1`, `true`, `0` or `false` throws `MODEL_FLAG`, and a dash of an
  `a:custDash` without its lengths, or with one under nought, throws `MODEL_LINE_DASH`. PowerPoint
  refuses to open such a file.
- `parseEffects` takes the part's name as its second argument, for the errors it throws.
- `themedFill`, `themedLine` and `themedEffects` take a theme or `null`, for a sheet without one.

`validate`: `V030` reads a short row the same way, `V032` warns of a table's style only where
neither the file nor PowerPoint defines it, and `V012` no longer calls an `a:extLst` in the list of
table styles fatal, since PowerPoint opens such a file. `V033` knows two more styles that PowerPoint
repairs: one with a colour that is not six hex digits, and one with a shadow without a colour.
