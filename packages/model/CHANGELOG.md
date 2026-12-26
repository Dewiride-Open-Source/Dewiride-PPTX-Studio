# @pptx-studio/model

## 0.6.0

### Minor Changes

- f3d7dcd: Tables are drawn, and drawn as PowerPoint draws them. `renderSlide`, `mountSlide` and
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

### Patch Changes

- Updated dependencies [f3d7dcd]
- Updated dependencies [f3d7dcd]
- Updated dependencies [f3d7dcd]
  - @pptx-studio/paint@0.5.0

## 0.5.1

### Patch Changes

- 51f0fcd: Built with tsdown 0.23.11. The code does the same and the types are the same; the internal chunks have new
  file names, and every declaration is exported where it is declared.
- Updated dependencies [51f0fcd]
- Updated dependencies [51f0fcd]
  - @pptx-studio/opc@0.1.4
  - @pptx-studio/geometry@0.1.3
  - @pptx-studio/paint@0.4.2
  - @pptx-studio/xml@0.1.3

## 0.5.0

### Minor Changes

- db00af0: `tableBackground` now returns the table background's two layers, `{ fill, effects }`, each taken
  from `a:tblPr` where it writes one and from the style's `tblBg` otherwise. An empty `a:effectLst` in
  `a:tblPr` removes the style's effect, as PowerPoint draws it, and `themedEffects` follows an
  `effectRef` into the theme. `tableCellDiagonals` gives a cell's diagonals as drawn: the anchor's
  own `a:lnTlToBr` and `a:lnBlToTr` across its whole span, a covered position's never, and swapped in a
  right-to-left table.

  validate's `V034` also warns on every line a covered cell writes, which PowerPoint keeps on save
  and never draws, and on a border written under a position no `a:tc` reached.

## 0.4.0

### Minor Changes

- 7d2c88e: A table cell's fill, borders and text now come from its style the way PowerPoint draws them.
  `tablePartsAt` names the parts that reach a grid position, and `TABLE_PART_ORDER` is the order they
  compose in. `tableCellFill`, `tableBackground` and `tableEdgeLine` resolve one property each and
  name where it came from: a part, `tblBg`, `a:tcPr`, `a:tblPr` or the default grid. Merged cells and
  the owner of every edge segment follow what PowerPoint drew. `tableTextLayer` gives the style's
  bold, italic, faces and colour as run properties for the text cascade. `DEFAULT_GRID_LINE` is the 1-pt black line a table with no
  built-in style draws. `TextContext.cell` puts a cell's list style and its style's text layer into
  the text cascade, and `Origin` gains `cell` and `tableStyle`. A position or edge a table does not
  have throws the new `MODEL_TABLE_POSITION`.

  validate adds `V034`, a warning on a table cell that writes a border PowerPoint draws from the cell
  across the edge instead, where that cell writes none or a different one.

## 0.3.0

### Minor Changes

- ae2e566: A table's style is the one PowerPoint draws. `BUILTIN_TABLE_STYLES` is PowerPoint's own Table
  Styles gallery: 74 styles, each with its GUID, its name and the `a:tblStyle` PowerPoint writes for
  it. `tableStyleOf(table)` returns the built-in a table's GUID names, in any case, or `null` for
  PowerPoint's default 1-pt black grid; nothing in `ppt/tableStyles.xml` changes which. `builtinTableStyle`
  and `parseTableStyle` read a `CT_TableStyle` into its thirteen parts. An inline `TableStyleRef` now
  carries its `id`, a style GUID without braces or with padding throws `MODEL_TABLE_ATTR`, and
  `MODEL_ERROR_CODES` lists every code, including the new `MODEL_TABLE_STYLE`.

  validate adds `V032`, a warning on a table that names no built-in style, and `V033`, refusing the
  table-style forms PowerPoint repairs.

## 0.2.1

### Patch Changes

- b58dd19: Built with tsdown 0.23. The declarations take a new shape, and the API is unchanged.

  - Every value is exported where it is declared (`export declare function …`), not in a trailing
    `export { … }`.
  - The types are exported in one `export type { … }`.
  - The JavaScript is byte-for-byte what 0.22 emitted.
  - In geometry, opc, validate and xml, the source maps name fewer symbols.

- Updated dependencies [b58dd19]
  - @pptx-studio/opc@0.1.3
  - @pptx-studio/xml@0.1.2
  - @pptx-studio/geometry@0.1.2
  - @pptx-studio/paint@0.4.1

## 0.2.0

### Minor Changes

- e8ba475: A table is parsed, and its grid is the one PowerPoint draws.

  `Shape.table` carries the `a:tbl` of a `p:graphicFrame`: the `a:tblPr` flags and style source, every
  `a:gridCol`, every `a:tr` with its cells, and each cell's spans, body and `a:tcPr` as written.
  `tableGrid` resolves the merges by the rule C7 measured (`tables.json`, 76 of 76 tables PowerPoint
  opened as written and 21 it authored itself): each `a:tc` takes the next column, the spans on the
  anchor are the whole story, a covered position is covered whatever its own attributes say, a span
  stops at the edge or at the first claimed position, and `hMerge`/`vMerge` change nothing. `a:tr/@h`
  is a minimum, a column is never narrower than its cells' side margins plus 2 pt, and the frame's
  `a:ext` says nothing about the drawn size. A table attribute of the wrong type throws
  `MODEL_TABLE_ATTR`.

  `@pptx-studio/validate` gains `V030`, a warning on a table whose rows, spans and flags disagree —
  PowerPoint opens it silently and rewrites it on the next save — and `V031`, fatal on the missing or
  mistyped table attributes PowerPoint repairs. The downstream packages carry the new rules and the
  new field; nothing they draw changes.

## 0.1.4

### Patch Changes

- Updated dependencies [da4dc86]
  - @pptx-studio/paint@0.4.0

## 0.1.3

### Patch Changes

- Updated dependencies [33a6f9d]
  - @pptx-studio/paint@0.3.0

## 0.1.2

### Patch Changes

- Updated dependencies [2f84efc]
  - @pptx-studio/paint@0.2.0

## 0.1.1

### Patch Changes

- 76b505c: Published with a provenance attestation. The first release went out over a token rather than OIDC, and npm attests automatically only on the OIDC path, so the registry recorded no attestation and `npm audit signatures` could not verify these packages. Nothing else about them has changed.
- Updated dependencies [76b505c]
  - @pptx-studio/geometry@0.1.1
  - @pptx-studio/opc@0.1.1
  - @pptx-studio/paint@0.1.1
  - @pptx-studio/xml@0.1.1

## 0.1.0

### Minor Changes

- 7d905f4: First release.

  `@pptx-studio/render-svg` turns a slide into an SVG string, and `pptx-studio render`
  does it from the command line with no browser and no LibreOffice — text included,
  measured out of the font's own tables. The other nine packages are what those two
  are built on and are published because they have to be, not because their surface
  is settled.

  Everything here is pre-1.0 and the API will change. What will not change without a
  very good reason is what the writer does to a package it was not asked to edit: a
  part nobody touched is re-emitted byte for byte, across all 54 decks in the corpus.

### Patch Changes

- Updated dependencies [7d905f4]
  - @pptx-studio/geometry@0.1.0
  - @pptx-studio/opc@0.1.0
  - @pptx-studio/paint@0.1.0
  - @pptx-studio/xml@0.1.0
