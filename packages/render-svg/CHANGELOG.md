# @pptx-studio/render-svg

## 0.7.0

### Minor Changes

- 9df3ab7: Text sits where PowerPoint puts it at any line spacing and in any typeface, not only at single
  spacing in the six faces that had been measured.

  What you will see in a rendered slide:

  - **Lines.** A line break ends its line. The first line wraps by its own indent or bullet, and `marR`
    narrows the column. Commas and full stops hang, and are kept from starting a line, only in text tagged
    Japanese or Chinese. A soft hyphen draws its hyphen.
  - **Blocks.** Empty paragraphs keep their space and take no bullet or number. `spcFirstLastPara` is
    honoured, and `anchorCtr` centres the whole block. A bullet stays beside centred and right-aligned
    text.
  - **Stretching.** `dist` spreads letters and not only spaces, `just` spreads Japanese, Chinese and Korean
    text, and `thaiDist` spreads Thai.
  - **Vertical text.** Bullets and glyphs are centred at every spacing, and a WordArt column follows its
    line spacing and breaks by the word.
  - **Rules and highlights.** Underlined neighbours share one place, no underline leaves its own line, and a
    highlight is one band as deep as every face on the line. Upright and stacked text can be underlined,
    struck and highlighted.

  `text`:

  - `lastLineHeight` and `baselineDrop` take the advance, the size and a face's box, and
    `ParagraphBox.metrics` is `box`. Any face's box from `createFaceBoxProbe` answers, so
    `faceLineMetrics`, `hasFaceLineMetrics`, `MEASURED_FACE_METRICS`, `APPROXIMATE_FACE_METRICS`,
    `FaceLineMetrics` and `baselineShare` are gone.
  - `wrapText` takes `measureHyphen(index)` in place of `hyphenWidthPt`, and optionally `firstWidthPt` and
    `holdsMarksAt`, which `breakOpportunities` takes too. Without it no mark is held or hung.
    `LineBox.measuredEnd` is `visibleEnd`, before the spaces a line closes with, and `hangs` says whether
    its last mark hangs.
  - `underlineRules` takes the runs that share a rule, as `RuledRun`s, in place of one size and one face,
    and `decoratedStretches` is gone. `uprightPen` and `stackedPen` take `centrePt`.
  - New: `sharedSplit`, `naturalDescent`, `CENTRED_SPLIT`, `centredDrop`, `paragraphSpace`, `holdsMarks`,
    `spreadsCharacters`, `isThai`, `highlightReach`, `columnHighlightReach` and `SOFT_HYPHEN`.

  `render-svg`:

  - `ResolvedParagraph` holds `segments`, one for each stretch between breaks, in place of `runs` and
    `endRun`, and has `marginRight`. `ResolvedRun` has `lang` and `altLang` and no `hardBreak`.
    `ResolvedFrame` has `spcFirstLastPara` and `lnSpcReduction` and no `fontScale`: sizes arrive scaled.
  - `TextLine` has `highlights` and `rules`, and its `bullet` is a list of pieces. `TextPiece` has
    `letterSpacingPt`, `wordSpacingPt` and `kerned`, and no `source`, `highlight` or `rules`. Every
    `strutPt` is gone, and so are `TextLine`'s `sizePt` and `wordSpacingPt`.
  - `highlightNodes` and `ruleNodes` hand over what is painted behind and over one line.
  - `RENDER_TEXT_UNSUPPORTED` is gone, because nothing throws it. So are `SHIFT_SIZE_RATIO`,
    `SMALL_CAPS_RATIO`, `alignOffset`, `capStretches`, `stretches`, `strutHeight` and `PieceRule`.

  `render-dom`: every baseline in the HTML layer is within 0.001 of a pixel of the layout's, where it had
  been up to 3 pixels low, and text is painted there and not on the nearest whole pixel. Blocks and lines
  are placed by `transform`, not by `left` and `top`. The page's own text styles no longer reach the
  layer.

### Patch Changes

- 51f0fcd: Built with tsdown 0.23.11. The code does the same and the types are the same; the internal chunks have new
  file names, and every declaration is exported where it is declared.
- Updated dependencies [51f0fcd]
- Updated dependencies [9df3ab7]
  - @pptx-studio/geometry@0.1.3
  - @pptx-studio/model@0.5.1
  - @pptx-studio/paint@0.4.2
  - @pptx-studio/text@0.3.0

## 0.6.6

### Patch Changes

- Updated dependencies [db00af0]
  - @pptx-studio/model@0.5.0

## 0.6.5

### Patch Changes

- Updated dependencies [7d2c88e]
  - @pptx-studio/model@0.4.0

## 0.6.4

### Patch Changes

- Updated dependencies [ae2e566]
  - @pptx-studio/model@0.3.0

## 0.6.3

### Patch Changes

- b58dd19: Built with tsdown 0.23. The declarations take a new shape, and the API is unchanged.

  - Every value is exported where it is declared (`export declare function …`), not in a trailing
    `export { … }`.
  - The types are exported in one `export type { … }`.
  - The JavaScript is byte-for-byte what 0.22 emitted.
  - In geometry, opc, validate and xml, the source maps name fewer symbols.

- Updated dependencies [b58dd19]
  - @pptx-studio/geometry@0.1.2
  - @pptx-studio/paint@0.4.1
  - @pptx-studio/text@0.2.2
  - @pptx-studio/model@0.2.1

## 0.6.2

### Patch Changes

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

- Updated dependencies [cbc60d4]
  - @pptx-studio/text@0.2.1

## 0.6.1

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

## 0.6.0

### Minor Changes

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

## 0.5.0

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

### Patch Changes

- Updated dependencies [da4dc86]
  - @pptx-studio/paint@0.4.0
  - @pptx-studio/model@0.1.4

## 0.4.0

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

### Patch Changes

- Updated dependencies [33a6f9d]
  - @pptx-studio/paint@0.3.0
  - @pptx-studio/model@0.1.3

## 0.3.0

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

### Patch Changes

- Updated dependencies [2f84efc]
  - @pptx-studio/paint@0.2.0
  - @pptx-studio/model@0.1.2

## 0.2.0

### Minor Changes

- 55f3073: `TextOptions.cssFamilyFor` decides what a run's `font-family` says.

  `renderSlide` wrote the run's own family, quoted, which is right for a renderer that measures and
  draws through the same name and wrong for one that measured elsewhere. The hook is called once per
  piece with the run's family, weight and style; it defaults to the quoted family, so a caller that
  passes nothing emits byte-identical markup. `fontStack` takes the face a run was drawn in as a
  second argument and leads with it, deduplicated as before.

### Patch Changes

- Updated dependencies [55f3073]
  - @pptx-studio/text@0.2.0

## 0.1.1

### Patch Changes

- 76b505c: Published with a provenance attestation. The first release went out over a token rather than OIDC, and npm attests automatically only on the OIDC path, so the registry recorded no attestation and `npm audit signatures` could not verify these packages. Nothing else about them has changed.
- Updated dependencies [76b505c]
  - @pptx-studio/geometry@0.1.1
  - @pptx-studio/model@0.1.1
  - @pptx-studio/paint@0.1.1
  - @pptx-studio/text@0.1.1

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
  - @pptx-studio/model@0.1.0
  - @pptx-studio/paint@0.1.0
  - @pptx-studio/text@0.1.0
