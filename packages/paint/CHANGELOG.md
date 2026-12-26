# @pptx-studio/paint

## 0.5.0

### Minor Changes

- f3d7dcd: Lines end, bend and turn where PowerPoint draws them, checked against 569 lines it drew and the
  borders of 392 pictures.

  What you will see in a rendered slide:

  - **Arrowheads.** A line stops inside its head, where it used to show past the point. A head points
    away from the line at a bend, an open arrow has its own sizes and a sharp corner, and a shape of
    several paths has one head at its start and one at its end.
  - **Dashes and caps.** Dashes start where the line does, not under its head, and a closed outline's
    start at its last edge. A square cap lengthens a dashed line at its two ends.
  - **Inset pens.** `algn="in"` paints the right-hand half of a pen twice as wide, whichever way the
    outline runs. A straight line with one used to be missing.
  - **Pixels.** Where you name a width, slanted and bent lines lie on the same pixels as in
    PowerPoint's own export, and a line one pixel wide is as light as there.
  - **See-through lines** are no darker under their heads.
  - **Picture borders** have PowerPoint's corners round a picture of any outline, and their dashes start
    where PowerPoint's do.
  - **Very short dashes** are seen: none is shorter than a thousandth of its line's width.

  `paint`:

  - `lineHead` and `headPens` say what a head is, how much of the line it takes and which way it
    points. They replace `markerGeometry`, `markerPen` and `markerOvershoot`, which described an SVG
    marker. The names that went with those are gone: `MARKERS`, `MARKER_SIZE`, `MARKER_SIZE_NAMES`,
    `MARKER_TYPE_NAMES`, `isMarkerSizeName`, `isMarkerTypeName`, `MIN_MARKER_PEN`, `Marker`,
    `MarkerAnchor` and `MarkerGeometry`. `LINE_END_TYPES`, `LINE_END_SIZES`, `MIN_HEAD_PEN`,
    `MIN_FILLED_PEN` and `PEN_UNIT` are new.
  - `dashArray` shortens the dashes for a round cap only, and `svgStroke` answers `butt` for a dashed
    line with a square one: lengthening that line at its two ends is the caller's.
  - `deviceStrokeWidth` is gone: `devicePen` gives the same width. `devicePen` takes a third argument
    for a line in a shape turned by other than quarters, which is as wide as it is written.

  `render-svg` draws heads as paths and no longer as `<marker>`s, and an inset pen as a filled band
  and no longer as a clipped stroke. A node with `data-device` lies on the pixels of the width you
  named.

- f3d7dcd: Shadows, glows, blurs and soft edges are drawn as PowerPoint draws them, checked against 250 drawings
  it made.

  What you will see in a rendered slide:

  - **Soft edges** fade the rim of a picture and leave the rest as sharp as it was. They used to blur
    all of it.
  - **Nothing is cut off.** A shadow, a glow or a soft edge is of all that is painted: the outer half of
    a wide line, an arrow's head, a table's borders.
  - **Glows and soft edges** are as deep in every direction. They went 1.4 times as far at a corner.
  - **Inner shadows** lie on the side PowerPoint has them on, under the shape's line, and only where the
    shape is filled.
  - **Several effects on one shape** follow one another: a shadow of a soft-edged picture is as soft as
    the picture.
  - **Every line of a shape lies over every fill of it**, so the lines inside `chartPlus`, `chartStar`,
    `chartX` and cloud callouts are seen.

  `paint`:

  - A `FilterGraph` is the list of its steps, and the last one makes the picture. Its `margin`,
    `primitives` and `result` are gone, and so are `effectMargin` and `shadowBox`: `filterRegion` gives
    the room a graph paints in.
  - `effectFilter(effects, box, ink, colorOf)` takes the rectangle of what is painted beside the shape's
    box. The inner shadow has a graph of its own, `innerShadowFilter`, because it goes under the lines.
  - The step `spread` moves an edge as far in every direction. It replaces `morphology`.
  - `EFFECT_INPUT` is thrown for a step that reads what no step before it makes.

  `render-svg` does not export `withEffects` any more.

### Patch Changes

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

## 0.4.2

### Patch Changes

- 51f0fcd: Built with tsdown 0.23.11. The code does the same and the types are the same; the internal chunks have new
  file names, and every declaration is exported where it is declared.

## 0.4.1

### Patch Changes

- b58dd19: Built with tsdown 0.23. The declarations take a new shape, and the API is unchanged.

  - Every value is exported where it is declared (`export declare function …`), not in a trailing
    `export { … }`.
  - The types are exported in one `export type { … }`.
  - The JavaScript is byte-for-byte what 0.22 emitted.
  - In geometry, opc, validate and xml, the source maps name fewer symbols.

## 0.4.0

### Minor Changes

- da4dc86: Edges land where PowerPoint's export puts them on the device grid.

  `devicePen` in `paint` gives a stroke its whole-pixel pen and, when that pen is odd, the half
  device pixel it sits past the rounded coordinate (F3, `snap.json`: 732 of 732 axis-aligned
  strokes). At a named width `render-svg` draws every rectilinear path — a rectangle, a horizontal or
  vertical line, a rectilinear `custGeom`, turned by a quarter or flipped — with
  `shape-rendering="crispEdges"`, and moves an odd pen half a device pixel down and right, so a
  whole-pixel stroke is one crisp row at every offset and a fill edge starts on the row the export
  starts it on. Curves, diagonals and turned rectangles stay antialiased where they lie; a clipped
  band stays antialiased under its clip.

  A named `height` now stretches the slide into its box, as the export stretches into its own
  whole-pixel box; with only a width the aspect holds. `render-dom` mounts the same tree.

## 0.3.0

### Minor Changes

- 33a6f9d: Line ends are drawn, and strokes round to the display's own pixels.

  `render-svg` draws the six `a:headEnd`/`a:tailEnd` heads as markers on the open ends of a stroked
  path, sized from the pen PowerPoint's export uses at every width: two points at or under a
  two-point line, the whole-pixel stroke above it, never under a device pixel (`markerPen` in `paint`,
  49 of 49 F2 cases). No renderer had drawn a line end before.

  `RenderOptions.devicePixelRatio` multiplies the named width for the stroke rule alone, so a slide at
  100 % on a 2x display carries the strokes of 200 % at the same CSS size; `render-dom` passes it
  through. The studio page passes the display's ratio and re-mounts when the window moves to another
  display.

## 0.2.0

### Minor Changes

- 2f84efc: Strokes are drawn at the width the slide is drawn at, so a zoom is a fresh mount and never a resize.

  PowerPoint's export, asked at seven widths from 120 to 3840 pixels, draws a stroke at its width
  rounded to whole device pixels and never under one, and a zero width as one pixel — 42/42 hairlines
  and 56/56 thin strokes, against every hand-written alternative (F2, `zoom.json`). `paint` gains
  `deviceStrokeWidth(widthEmu, pxPerPt)` and the floor it holds, `MIN_PX_PER_PT`. When
  `RenderOptions.width` names a device, `render-svg` rounds `stroke-width` and `stroke-dasharray` to
  its pixels and draws a dashed hairline solid; without one, the true width, and a hairline as
  `stroke-width="1" vector-effect="non-scaling-stroke"`. `MountedSlide.resize()` is gone from
  `render-dom`: mount again at the new width. The text layout is the same at every width.

  Bullets are drawn. `render-svg` lays out `a:buChar`, `a:buAutoNum` and `a:buBlip` through
  `@pptx-studio/text` and emits them in both renderers; an autonumber scheme the measurement could not
  read (`arabic1Minus`, `arabic2Minus`) throws `TEXT_AUTONUMBER_UNMEASURED` rather than drawing a
  guess. A bordered picture keeps its picture: the clipped outline band is its own path. An effect
  filter is written in points inside a `scale(12700)` pair — a rotated glow in an EMU-unit filter
  cost Chromium nine seconds a shape, and thirty milliseconds in points. `mediaFromStore(store)` is
  the one media resolver, shared by the CLI, the harness and the page. ADR 0054.

## 0.1.1

### Patch Changes

- 76b505c: Published with a provenance attestation. The first release went out over a token rather than OIDC, and npm attests automatically only on the OIDC path, so the registry recorded no attestation and `npm audit signatures` could not verify these packages. Nothing else about them has changed.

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
