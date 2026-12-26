# @pptx-studio/cli

## 0.4.6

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

- Updated dependencies [f3d7dcd]
- Updated dependencies [f3d7dcd]
- Updated dependencies [f3d7dcd]
  - @pptx-studio/render-svg@0.8.0
  - @pptx-studio/model@0.6.0
  - @pptx-studio/validate@0.5.2

## 0.4.5

### Patch Changes

- 51f0fcd: Built with tsdown 0.23.11. The code does the same and the types are the same; the internal chunks have new
  file names, and every declaration is exported where it is declared.
- Updated dependencies [51f0fcd]
- Updated dependencies [51f0fcd]
- Updated dependencies [9df3ab7]
  - @pptx-studio/opc@0.1.4
  - @pptx-studio/census@0.1.3
  - @pptx-studio/model@0.5.1
  - @pptx-studio/render-svg@0.7.0
  - @pptx-studio/text@0.3.0
  - @pptx-studio/validate@0.5.1
  - @pptx-studio/writer@0.1.7
  - @pptx-studio/xml@0.1.3

## 0.4.4

### Patch Changes

- Updated dependencies [db00af0]
  - @pptx-studio/model@0.5.0
  - @pptx-studio/validate@0.5.0
  - @pptx-studio/render-svg@0.6.6
  - @pptx-studio/writer@0.1.6

## 0.4.3

### Patch Changes

- Updated dependencies [7d2c88e]
  - @pptx-studio/model@0.4.0
  - @pptx-studio/validate@0.4.0
  - @pptx-studio/render-svg@0.6.5
  - @pptx-studio/writer@0.1.5

## 0.4.2

### Patch Changes

- Updated dependencies [ae2e566]
  - @pptx-studio/model@0.3.0
  - @pptx-studio/validate@0.3.0
  - @pptx-studio/render-svg@0.6.4
  - @pptx-studio/writer@0.1.4

## 0.4.1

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
  - @pptx-studio/census@0.1.2
  - @pptx-studio/text@0.2.2
  - @pptx-studio/model@0.2.1
  - @pptx-studio/render-svg@0.6.3
  - @pptx-studio/validate@0.2.1
  - @pptx-studio/writer@0.1.3

## 0.4.0

### Minor Changes

- cbc60d4: Linear time on hostile input, and a command oracle that cannot be split by the path it is handed.

  - **opc:** `sourcePartNameForRels` scans a name once, where it used to backtrack quadratically on a
    name holding many `/_rels/` segments (CodeQL `js/polynomial-redos`).

    It now also maps a name containing U+2028 or U+2029, which `isRelationshipPartName` already
    accepted. Before, `PartStore.danglingRelationships()`, documented never to throw, threw on such a
    deck, and census threw with it.

  - **text:** `decoratedStretches` finds the end of the rule with one backward scan. A run of spaces
    followed by a glyph no longer costs quadratic time. As before, only U+0020 is dropped; a tab or a
    no-break space still carries the rule.
  - **render-svg:** the same fix for the rules a slide draws. One unwrapped line of 2¹⁷ spaces took
    19 seconds to lay out and now takes milliseconds.
  - **cli:** `bisect --oracle command` puts the candidate path in `PPTX_STUDIO_CANDIDATE` and replaces
    `{}` with a quoted reference to it: `"$PPTX_STUDIO_CANDIDATE"`, or `"%PPTX_STUDIO_CANDIDATE%"` under
    cmd.exe.

    A temporary directory whose name holds a space, `&`, `$` or `%` is no longer split or expanded by
    the shell. **Breaking:** `{}` arrives quoted, so a command that quoted it itself must stop doing
    so.

### Patch Changes

- Updated dependencies [cbc60d4]
  - @pptx-studio/opc@0.1.2
  - @pptx-studio/text@0.2.1
  - @pptx-studio/render-svg@0.6.2

## 0.3.5

### Patch Changes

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

- Updated dependencies [e8ba475]
  - @pptx-studio/model@0.2.0
  - @pptx-studio/validate@0.2.0
  - @pptx-studio/render-svg@0.6.1
  - @pptx-studio/writer@0.1.2

## 0.3.4

### Patch Changes

- 6ceb245: A rectangular picture's border is drawn as PowerPoint's export draws it.

  At a named width the border is the device pen on the frame outset by half the true width, over
  the picture, with no clip: crisp when the width is a whole number of device pixels and antialiased
  otherwise (F3, `snap.json`: 48 of 48 borders). The path carries `data-band="out"`, and a zoom mask
  may let its crispness change with the pen as it lets `stroke-width` change. A picture that is not
  a rectangle keeps its double-width band clipped to the outside. `StrokePaint` gains `whole`, whether
  the pen is the true width in whole device pixels.

  The rule's own domain is now measured: every case fits it on the six widths that are an eighth of
  a pixel per point with a whole-pixel height, 239 and 227 of 242 at the two other whole-dpi,
  whole-height widths where an exact half rounds its width and its parity apart, an exact half
  rounds up at every power-of-two scale — which is every zoom the page has — and an `algn="in"`
  stroke, measured for the first time, sits a device pixel outside its rounded frame edge; the
  renderer's clipped band for it is up to a pixel and a half too far in, and the record says so.

- Updated dependencies [6ceb245]
  - @pptx-studio/render-svg@0.6.0

## 0.3.3

### Patch Changes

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

- Updated dependencies [da4dc86]
  - @pptx-studio/render-svg@0.5.0
  - @pptx-studio/model@0.1.4

## 0.3.2

### Patch Changes

- 33a6f9d: Line ends are drawn, and strokes round to the display's own pixels.

  `render-svg` draws the six `a:headEnd`/`a:tailEnd` heads as markers on the open ends of a stroked
  path, sized from the pen PowerPoint's export uses at every width: two points at or under a
  two-point line, the whole-pixel stroke above it, never under a device pixel (`markerPen` in `paint`,
  49 of 49 F2 cases). No renderer had drawn a line end before.

  `RenderOptions.devicePixelRatio` multiplies the named width for the stroke rule alone, so a slide at
  100 % on a 2x display carries the strokes of 200 % at the same CSS size; `render-dom` passes it
  through. The studio page passes the display's ratio and re-mounts when the window moves to another
  display.

- Updated dependencies [33a6f9d]
  - @pptx-studio/render-svg@0.4.0
  - @pptx-studio/model@0.1.3

## 0.3.1

### Patch Changes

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

- Updated dependencies [2f84efc]
  - @pptx-studio/render-svg@0.3.0
  - @pptx-studio/model@0.1.2

## 0.3.0

### Minor Changes

- 3622457: `render` on macOS lays text out on the box CoreText reads: `hhea` whatever `fsSelection` bit 7 says, rounded half up from the em ratio held as 16.16 fixed point, measured 248/248 on `macos-latest`. `FontBackend` gains `coretext` and `FaceMetrics` says which backend it was read for.
- 55f3073: `pptx-studio render` writes the face it measured a run in into the markup, and reads the face box
  the way the browser reports it.

  The SVG said `font-family="Calibri Light"` and nothing else, so a viewer picked its own face while
  the line breaks and origins had been computed for whatever stood in — the one place the two
  renderers could still disagree about what was drawn, open since ADR 0044. Every run now carries a
  list: the face this machine drew it in, then the face the deck asked for, then the substitution
  table's entry, then Calibri and Carlito, then `sans-serif`. `Calibri Light` drawn in Carlito reads
  `"Carlito", "Calibri Light", "Calibri", sans-serif`; a face the machine has leads its own list.

  `FontMeasurer` gains `cssFamilyFor`, answered from the resolved-face cache the measurer already
  filled, so it cannot name a face other than the one that measured. A face whose name cannot be
  written into a CSS shorthand is no longer claimed by the index, as a blank name already was not.

  The face box is rounded half up to a whole pixel at the size the browser reads it, and the
  ideographic baseline of a face with no `BASE` table is that rounded descent: T13 on a 2048 and a
  2000 em, 28 of 28 and 36 of 36, where the exact fraction scores 25 and 34. ADR 0052.

### Patch Changes

- 55f3073: The help text spells `this platform's own font directories` with its apostrophe, and the
  `render-dom` tarball carries `CHANGELOG.md` like the other eleven.
- Updated dependencies [55f3073]
  - @pptx-studio/render-svg@0.2.0
  - @pptx-studio/text@0.2.0

## 0.2.0

### Minor Changes

- 725ad6d: `renderDeck` takes only what it draws.

  Its options were the `render` verb's own, so a caller that wanted SVG strings passed
  `out`, `json` and `quiet` — three fields the function ignores — and five more it had no
  opinion about. `RenderDeckOptions` is the shape now: `slide`, `width`, `fontDirs`,
  `systemFonts` and `text`, all optional. `renderDeck(bytes)` is a whole call, and
  `renderDeck(bytes, { slide: 1, width: 640 })` is a thumbnail.

  `RenderOptions` is the verb's: it extends `RenderDeckOptions` with `out`, `json` and
  `quiet`, and `runRender` is what takes it. `RENDER_DEFAULTS` is gone, because the
  defaults are in `renderDeck` and `DEFAULT_WIDTH` is still exported. A width that is not
  a positive whole number now throws `CLI_WIDTH` instead of drawing an empty picture.

  Breaking: a call written against 0.1.0 passes three properties this shape does not have.
  Delete them, and delete any field you were only passing to satisfy the type.

- c1d7d7d: The face box is read from the table this machine's rasteriser reads.

  `pptx-studio render` took a face's ascent and descent from `OS/2.usWinAscent`/`usWinDescent`
  everywhere, or `sTypo` where `fsSelection` bit 7 is set. That is what Chromium answers through
  DirectWrite and it is not what Chromium answers through FreeType, which reads
  `hhea.ascender`/`descender`. Neither reading fits both: the first scores 12/12 against Windows and
  76/79 against Linux, the second 79/79 against Linux and 7/12 against Windows, and the misses are
  75.8 px and 100 px on a 1000 px em rather than roundings.

  On a Linux server — which is where this verb runs — the old reading put the IPA Gothic descent at
  195.8 px where the browser puts it at 120, 7.6% of the em on every line of Japanese text, moving
  every line break and every autofit decision.

  `indexFonts` now resolves a `FontBackend` from its platform, and `metricsOf` reads `hhea` under
  FreeType and `usWin` under DirectWrite, with bit 7 moving both onto `sTypo`. `FaceMetrics.source`
  gains `hhea`, which is also what a face carrying no `OS/2` now reports rather than claiming `usWin`
  while returning `hhea`'s numbers. macOS takes the DirectWrite reading and is unmeasured.

  **Breaking:** `facesIn` and `faceOf` take the backend as a third argument. There is no defensible
  default — a silent one would be a guess about the host — and `backendFor(platform)` is exported for
  callers that want the local answer.

  The rule is measured, not assumed: 79 real faces on a Linux runner against the 12 probe fonts T13
  built to disagree with themselves, both scored in
  `docs/adr/phase-3-text/0045-the-face-box-belongs-to-the-rasteriser.md`.

### Patch Changes

- 725ad6d: The ideographic baseline comes out of the font's `BASE` table.

  `pptx-studio render` placed every upright East Asian glyph on the face's box descent,
  which is right only for a face carrying no `BASE` table. Yu Gothic reports a box descent
  of 0.302 em and an ideographic baseline of 0.1201 em, so a vertical `eaVert` frame was
  drawn 0.18 em out of place on it — and the browser renderer, which asks Chromium, was
  never wrong about the same face.

  `sfnt.ts` now reads the `BASE` horizontal axis' `ideo` coordinate under the `DFLT`
  script, and `FaceMetrics` carries it as `ideographic`. Where there is none the box
  descent stands, and a coordinate outside the em answers zero, which is what
  `@pptx-studio/text`'s own probe does with an unusable one.

  The rule is measured, not assumed: four probe fonts whose `DFLT`, `latn` and `hani`
  coordinates all disagree settle it at 30 of 30 in `corpus/ground-truth/font-metrics.json`.
  Chromium reads `DFLT` and no other script — a `BASE` table naming only `latn`, `hani`
  and `kana` is ignored whole — and it reads the same coordinate for a Latin run as for a
  Han one, so the answer is a property of the face rather than of the text.

  A coordinate outside the em is handed over as written rather than clamped — Chromium
  reported 1.2 em for a font that says so — so both engines see the same unusable number
  and both answer zero.

- cec9ef2: Kerning is read through a type 9 GPOS Extension lookup.

  `pptx-studio render` measured every face whose `kern` feature sits behind an
  `ExtensionPosFormat1` subtable as having no kerning at all — no error, no diagnostic, just
  lines about a twelfth too wide, which moves every break and misfires autofit. Lato is such
  a face, in all eighteen of the styles a Linux runner carries, and so is most of what a
  modern font compiler emits: an extension is how a lookup reaches a subtable past the 64 KB
  a 16-bit offset can address, and compilers wrap unconditionally rather than only when they
  must.

  `sfnt.ts` read `if (u16(r, lookup) !== 2) continue`, so lookup type 9 was skipped along
  with mark attachment and cursive positioning, which genuinely do not move an advance. It
  now follows a type 9 lookup one level, to the type its `ExtensionPosFormat1` names at the
  32-bit offset from its own start, and reads the `PairPos` there. Exactly one level: the
  specification forbids an extension targeting another, so nothing recurses, and a subtable
  naming any other type is skipped as before.

  The rule is measured, not assumed. A twelfth probe font wraps the same `PairPos` the
  eleventh carries plainly, and Chromium drew the two identically at all six sizes and on
  all six strings — so the browser honours the wrapper and the reader was wrong rather than
  strict. Following one extension fits 72 of 72 in
  `corpus/ground-truth/font-metrics.json`, alone at the top; the reading that skipped it
  fits 66, exactly the six rows of the wrapped probe.

- cec9ef2: `renderDeck` substitutes a typeface nothing stands in for rather than refusing to draw.

  A deck naming `Calibri Light` on a Linux server holding 53 perfectly good faces threw
  `CLI_NO_FACE` and rendered nothing. The chain ran exact family, the substitution table,
  Calibri, Carlito — and then gave up, which is the one place the font guard's design was
  not applied: `FaceUse` carries `asked`, `drawn` and `substituted` so the answer can be
  "Calibri Light was drawn in DejaVu Sans" rather than an exception.

  Two steps now follow the measured chain. The shorter forms of the asked-for name, so
  `Calibri Light` draws in Calibri and `Segoe UI Semilight` in Segoe UI where the machine
  has them — DrawingML has no weight axis, so a style word is part of the typeface name.
  Then, past every named candidate, the first family by name draws the run. Both are
  reported as substitutions under the name the deck asked for, and neither displaces the
  measured chain: ADR 0033 scored PowerPoint's own last resort at 22 of 22 and a guess must
  not override a measurement.

  The choice is by family name, not by the order `readdir` returned, and the font walk now
  sorts its entries — so two machines holding the same faces draw the same picture, where
  before the answer was the filesystem's own.

  `CLI_NO_FACE` still throws, and now means exactly one thing: no font was found at all,
  which is nothing to draw with rather than an unusual typeface.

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
  - @pptx-studio/census@0.1.0
  - @pptx-studio/model@0.1.0
  - @pptx-studio/opc@0.1.0
  - @pptx-studio/render-svg@0.1.0
  - @pptx-studio/text@0.1.0
  - @pptx-studio/validate@0.1.0
  - @pptx-studio/writer@0.1.0
  - @pptx-studio/xml@0.1.0
