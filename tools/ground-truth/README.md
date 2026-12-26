# ground-truth

Experiments that ask the real Microsoft PowerPoint on this machine what it
actually does, rather than what a specification says it should.

Everything here is run **by hand**, needs PowerPoint installed, and is not part
of `pnpm check`. That is not laziness — a test that requires a licensed
application cannot gate a pull request. What CI can see is the _answers_, which
are committed as fixtures in [`corpus/ground-truth/`](../../corpus/ground-truth),
and the write-up in
[`docs/adr/phase-0-foundation/0007-ground-truth.md`](../../docs/adr/phase-0-foundation/0007-ground-truth.md).

## The experiments

### A — what does PowerPoint write into `ppt/fonts/*.fntdata`?

Save a deck twice, with `p:presentation/@saveSubsetFonts` flipped in between, and
read the EOT headers.

```bash
node tools/ground-truth/fonts/embedding/dump-fntdata.ts <deck.pptx> ... --json corpus/ground-truth/eot-headers.json
```

The one bit that matters is `TTEMBED_TTCOMPRESSED` (0x4) in the flags word at
offset 0x0C. It is set, always.

### B — will PowerPoint render an EOT we built?

```bash
node tools/ground-truth/fonts/embedding/build-deck.ts <dir> [<a-powerpoint-deck.pptx>]
node tools/ground-truth/fonts/embedding/verify-in-browser.ts <dir>     # is the FONT valid?
# open <dir>/probe-deck.pptx in PowerPoint, export slide1 as BMP, then:
node tools/ground-truth/fonts/embedding/analyse.ts <dir>
```

`graft-font.ts` puts one of those EOTs into a package PowerPoint itself wrote,
which is how the experiment separates "our EOT is wrong" from "our deck is
wrong":

```bash
node tools/ground-truth/fonts/embedding/graft-font.ts <pp-deck.pptx> <probe.eot> <typeface> <out.pptx>
```

**Read the controls before trusting a result.** The first run of this experiment
reported a pass that was not one: the deck opened cleanly, `Font.Embedded`
returned `msoTrue`, and the slide showed eight perfectly good letters — from a
substituted font. Only the row in a deliberately-absent typeface gave it away.

### C — which colour space does DrawingML compute in?

```bash
node tools/ground-truth/paint/colour/transforms/build-deck.ts <dir>
# open <dir>/swatch-deck.pptx in PowerPoint, read colours back and export BMPs
node tools/ground-truth/paint/colour/transforms/analyse.ts <dir> --fixture corpus/ground-truth/color-transforms.json
```

### C2 — the colour questions C did not ask _(added in 2.6)_

Every swatch in experiment C was built on `a:srgbClr` or `a:schemeClr`, on purpose, so a
disagreement was attributable to the transform rather than to the base. That left four of the six
bases, all three alpha operators, any non-identity `clrMap` and the whole percentage grammar
unmeasured. C2 measures them.

```bash
node tools/ground-truth/paint/colour/bases/build-deck.ts <dir>
powershell -File tools/ground-truth/paint/colour/bases/read.ps1 -Dir <dir>
node tools/ground-truth/paint/colour/bases/analyse.ts <dir> --fixture corpus/ground-truth/color-bases.json
```

Unlike C, the readback is scripted: `tools/ground-truth/paint/colour/bases/read.ps1` opens each deck with
`Open2007(OpenAndRepair:=msoFalse)`, reads `Fill.ForeColor.RGB` and `Fill.Transparency`, and exports
every slide as a BMP. Transparency is why the object model is read at all — a translucent swatch's
pixel is a composite with the swatch behind it.

**One question per package, and that is a finding rather than a preference.** The first run grouped
the probes into six topical decks; one came back _repaired_, with the only sentence PowerPoint ever
says and no indication which of sixty-seven swatches caused it. A repaired deck measures the repair.
Split into 21 single-question packages, the same run localised it immediately: an `a:hslClr/@hue`
outside `ST_PositiveFixedAngle`. Those swatches are flagged `fromRepairedDeck` in the fixture and
excluded from every assertion.

### C3 — gradients, and the 54 pattern tiles _(added in 2.7)_

Two halves, and the cheap one came first.

**Ask PowerPoint to author the fills** — `tools/ground-truth/paint/fills/author.ps1`, then unzip
`ppt/slides/slide1.xml` from what it saved. `Fill.Patterned(i)` over the whole `MsoPatternType` range,
`Fill.TwoColorGradient` over every style and variant, and the 24 preset gradients — then read what
PowerPoint wrote. One script, and it settled three things before a probe existed: exactly 54 pattern
values are accepted and PowerPoint spells each name into `a:pattFill/@prst` itself; a two-colour
gradient is written with **two** stops, not 33; and `a:gsLst` comes out **unsorted** in PowerPoint's
own from-centre fill. Nothing else in this directory is as high-yield per line.

**Then measure what it paints.**

```bash
node tools/ground-truth/paint/fills/build-deck.ts <dir>
powershell -File tools/ground-truth/paint/fills/read.ps1 -Dir <dir>
node tools/ground-truth/paint/fills/analyse.ts <dir> --fixture corpus/ground-truth/fills.json
npx prettier --write corpus/ground-truth/fills.json
node tools/ground-truth/paint/fills/write-tables.ts
```

The last step regenerates the two tables `@pptx-studio/paint` ships. Neither is hand-written and
`fill.test.ts` re-derives both from the fixture, so a measured constant cannot quietly become
somebody's memory of one.

Three things about the rig are worth copying rather than rediscovering:

- **A gradient has no single colour**, so unlike C and C2 the object model is nearly useless here —
  `Fill.ForeColor.RGB` returns one number for a whole ramp. The bitmap is the oracle. COM is kept
  for two things it does better: `Fill.GradientStops` proves the file order, and `Fill.Pattern`
  round-trips the enumeration.
- **Every rectangle is a whole number of points.** The slide is 960 × 540 pt and one point is 12700
  EMU, so at 960, 1920 or 3840 pixels wide every shape edge lands on a pixel boundary. Without that,
  an edge falls mid-pixel and the edge pixel is a blend with the slide behind it.
- **A pattern tile can only be read at 1280 × 720**, which over a 13.333-inch slide is exactly 96
  DPI. The tile turns out to be a fixed physical size — 8 px at 96 DPI — so at 1920 it is resampled
  to 12 px and every diagonal picks up a grey edge. The other three widths are exported anyway,
  because the _period_ at four resolutions is what proves the tile is physical rather than
  device-fixed or shape-relative.

Fifteen of the 144 probes are hostile and each is alone in its package. Seven were refused, and
because of that split each refusal names its own cause instead of taking seven other answers with it.

### C4 — the stroke, and the things drawn around it _(added in 2.8)_

Same two halves as C3, and the cheap one first again.

**Ask PowerPoint to author the strokes** — `tools/ground-truth/paint/lines/author.ps1`, then unzip
`ppt/slides/slide1.xml` from what it saved. `Line.DashStyle` over the whole
`MsoLineDashStyle` range, `Line.Style`, `Line.InsetPen`, the arrowhead triples, and
`Shadow.Type` over `msoShadow1`..`msoShadow43` plus glow, soft edge and reflection.
One script, and it settled six things before a probe existed — among them that two of the twelve
dash styles differ **only by `@cap`**, that PowerPoint writes `@cap` for nothing else,
and that twenty of the forty-three shadow presets save as `a:prstShdw`, an element no renderer
this project has read implements.

**Then measure what it paints.**

```bash
node tools/ground-truth/paint/lines/build-deck.ts <dir>
powershell -File tools/ground-truth/paint/lines/read.ps1 -Dir <dir>
node tools/ground-truth/paint/lines/analyse.ts <dir> --fixture corpus/ground-truth/lines.json
npx prettier --write corpus/ground-truth/lines.json
node tools/ground-truth/paint/lines/write-tables.ts
```

The last step regenerates the three tables `@pptx-studio/paint` ships — the dash arrays, the
compound divisions and the arrowheads. None is hand-written and `line.test.ts` re-derives all
three from the fixture.

Four things about this rig are worth copying rather than rediscovering:

- **A position is a better measurement than a pixel.** An antialiased edge crosses half coverage
  somewhere _inside_ one pixel, and interpolating between the two straddling samples locates it to
  about a tenth of one. So the fixture stores sub-pixel **crossings**, in points, and keeps a raw
  profile only where the answer really is a shape — a blur's falloff, an arrowhead's silhouette.
  That is what makes a four-width dash segment measurable to better than half a percent.
- **Placement is absolute, not a grid.** C3 let the builder place each probe. A stroke is drawn
  _around_ its geometry, so half of what is being measured is outside the shape's own rectangle: a
  square cap on a 24pt line paints 12pt past the endpoint and a 24pt blur reaches 24pt past the
  shape. Every probe states its rectangle **and its read window** in points on the slide.
- **Leave more room than looks necessary.** Two separate rounds of this experiment measured the
  neighbouring shape instead of the intended one — a 36pt compound stroke reaches 22pt outside its
  own rectangle, and a doubled shadow grew up into the row above's window. Both produced
  plausible-looking numbers rather than errors.
- **Fit the model; do not threshold it.** An ellipse's silhouette reaches the shaft's own height well
  inside its back edge, so thresholding one reports every oval about nine percent short. Fitting the
  outline family recovers the extent and the residual says whether the family was right.

Fifteen of the 213 probes are hostile and each is alone in its package. **Thirteen were refused**,
against seven of fifteen in C3: every enumeration in the stroke vocabulary is policed, and the only
two that get through are both `a:custDash` degeneracies.

### C5 — what a shape inherits, and from where _(added in 2.9)_

Two halves again, and this time the cheap half answered the sub-phase's central architectural
question outright.

**Ask PowerPoint to author the inheritance** — `tools/ground-truth/model/sheets/author.ps1`, then unzip the slide,
layout and master parts from what it saved. Three slides on one layout: one untouched, one typed
into, one nudged a single point. **Only the nudged one has an `a:xfrm`**, and it has the whole
resolved rectangle, inherited two hops and baked in at once. Typing does not create geometry. That
is architectural bet 3 confirmed by the format's own author, for the cost of one script — along with
the eleven stock layouts' placeholder sets, the forty-two theme shape styles, and a two-master deck
whose 22 layouts sit in one flat folder.

**Then measure what it resolved.**

```bash
node tools/ground-truth/model/sheets/build-deck.ts <dir>
powershell -File tools/ground-truth/model/sheets/read.ps1 -Dir <dir>
node tools/ground-truth/model/sheets/analyse.ts <dir> --fixture corpus/ground-truth/sheets.json
npx prettier --write corpus/ground-truth/sheets.json
```

**The measurement is a position, and PowerPoint reports it directly.** C3 and C4 sampled bitmaps
because a fill and a stroke are pictures; an inheritance is not. A placeholder with no `a:xfrm`
of its own still has a position, `Shape.Left` reports it in points exactly, and that is the
resolver's own answer read out of the resolver rather than reconstructed from what it painted. So
every candidate parent gets a rectangle no other candidate shares — five bands of seven boxes, 80
points apart in y and 130 in x — and **the box a probe lands in names the parent it matched**. One
number, no fitting, no error bars, and the whole run takes about a minute. Bitmaps are exported
anyway, for a human to look at; nothing depends on them.

Three things about this rig are worth copying rather than rediscovering:

- **A repaired deck is not a measurement.** Four clean-looking decks came back REPAIRED and their
  readings were of files PowerPoint had rewritten. Bisecting eight variants localised it to one
  attribute value: a slide master may carry only `title`, `body`, `dt`,
  `ftr`, `sldNum` and `hdr`. A second bisection found that every master must own
  its own theme part. Both rules are now hostile probes, so nobody has to find them twice.
- **A probe must not declare the thing it is asking about.** The two-hop _style_ probes first
  reported the layout's magenta position marker rather than the master's style, because the shared
  placeholder helper carried a fill. A plausible colour, and the wrong question answered.
- **Two identical overrides cannot tell you which one applied.** The colour-map precedence probe had
  to be rebuilt with a slide override that _disagrees_ with its layout's before it said anything.

Twenty-three of the 37 packages are hostile and each is alone in its own file; 16 were refused or
repaired.

### C6 — what a group does to the shapes inside it _(added in 2.10)_

Third sub-phase running that the cheapest thing in this directory was the highest-yield.

**Ask PowerPoint in writing, first** — `tools/ground-truth/render/transforms/author.ps1`, then unzip what it saved. `a:xfrm`
carries `@rot`, `@flipH` and `@flipV` and says nothing about the order they compose in, and the two
readings are not equivalent: for any reflection `F R(t) F = R(-t)`, so they differ by the **sign of
the angle**. Hand PowerPoint a shape already rotated 30 degrees, ask it to mirror the shape, and read
back what it writes. It wrote `rot="19800000" flipH="1"` — minus thirty — at 30, 45, 120 and 200
degrees and on both axes. Only a renderer that flips _before_ it rotates has to negate the angle to
reproduce a mirrored figure. One script, and the sub-phase's central question was settled before a
probe existed — along with what a group resize writes (the group's `ext`, and nothing else) and what
`Ungroup` bakes.

**Then measure what a group does.**

```bash
node tools/ground-truth/render/transforms/build-deck.ts <dir>
powershell -File tools/ground-truth/render/transforms/read.ps1 -Dir <dir>
node tools/ground-truth/render/transforms/analyse.ts <dir> --fixture corpus/ground-truth/transforms.json
npx prettier --write corpus/ground-truth/transforms.json
pnpm build && node tools/ground-truth/render/transforms/verify-render.ts <dir>
```

The measurement is C5's again and cheaper still: a leaf inside a group has no slide position of its
own, the group's transform gives it one, and `Shape.Left` reports it. Confirmed against PowerPoint's
own output to four decimal places — a child of a group turned 30 degrees and mirrored reported
`L=321.2435302734375`, and `x="4079793"` appears in the file once that group is ungrouped. So 46 of
the 67 probes need no bitmap at all.

Four things worth copying:

- **Read the shapes twice.** `GroupItems(i).Rotation` reports the _composed_ rotation while
  `HorizontalFlip` reports the child's own attribute. The reader therefore ungroups everything **in
  memory** and reads again; nothing is saved, and `Saved` is forced true before the close.
- **A colour is not an answer; a position is.** The `a:grpFill` probes read a colour and needed a
  _rectangle_ out of it. Every gradient slide carries a reference shape with the identical gradient
  over a known rectangle, drawn behind everything, so a sampled colour turns back into a fraction
  along the ramp — and two fractions solve for the span outright. Without it the first run compared a
  `grpFill` child against the group's own ground and found white, because a group's fill is not
  painted at all.
- **One angle is not a rule.** At 45 degrees a rotated child in a non-uniformly scaled group came
  back with its two extents swapped. Eighteen angles turned that into a quadrant snap that rounds
  halves up, and refuted the two `|sin|`-versus-`|cos|` forms anybody would write first.
- **Close the loop the other way.** `verify-render.ts` renders the same decks with `render-svg`,
  rasterises them in Chromium at PowerPoint's export size, and reads PowerPoint's own sample points.
  It found a bug nothing else did: `svgStops` returns a fraction and the renderer divided it by a
  hundred thousand again, collapsing every gradient to its last stop. Seventeen samples at once, and
  not one unit test.

### C7 — which cells a merge covers _(added in 4.1)_

```bash
powershell -File tools/ground-truth/model/tables/grid/author.ps1 -Dir <dir>
node tools/ground-truth/model/tables/grid/build-deck.ts <dir>
powershell -File tools/ground-truth/model/tables/grid/read.ps1 -Dir <dir>
node tools/ground-truth/model/tables/grid/analyse.ts <dir> --fixture corpus/ground-truth/tables.json
npx prettier --write corpus/ground-truth/tables.json
```

A table cell has four attributes that say the same thing twice: `gridSpan`/`rowSpan` on the cell
that grows, `hMerge`/`vMerge` on the cells it grows over. The schema ties neither pair to the other,
so the probes disagree on purpose — a span with no flag, a flag with no span, spans that collide,
spans past the edge, negative spans, rows with the wrong number of cells — and 95 packages of one
table each ask PowerPoint which cell every grid position belongs to.

**The object model answers the occupancy question directly.** `Table.Cell(r, c).Shape` reports a
rectangle for every position, and a covered position reports its _anchor's_: the second cell of a
two-column merge answers `216 × 36` at the first cell's left edge. So every candidate rule predicts a
rectangle per position from the column widths and row heights PowerPoint also reports, and one
number per position decides — no bitmap, no fitting. Seven candidates were scored and one fits all 89
probes PowerPoint opened as written; the flags-only reading a person writes first fits 57.

Three more things the same run settled: the frame's `a:ext` says nothing about how big a table is
drawn (the grid's sums do, 89/89 against 75/89), `a:tr/@h` is a minimum the content grows
(85/85 against 81/85), and a column is never narrower than its cells' side margins plus two points
(88/88 against 84/88 for "as written"). The `resaved/` copies are what PowerPoint wrote back: a
missing flag added, a stray one dropped, a losing span deleted, a short row padded, a fifth cell
dropped, an unknown `a:tableStyleId` discarded and a built-in one kept.

**PowerPoint authors the same thing** in `author.ps1`: twelve merges and splits and nine resizes,
each logged with the grid its object model reported, so the rule fitted on the probes is also
scored against the markup PowerPoint's own writer produces — including its canonical form for a
block merge, which puts `rowSpan` on every horizontally covered cell of the anchor's row and
`gridSpan` on every vertically covered cell of its column.

### C8 — the built-in table styles, and which style a table draws _(added in 4.2, asked again in 4.4)_

```bash
powershell -File tools/ground-truth/model/tables/styles/author.ps1 -Dir <dir> -Discover
powershell -File tools/ground-truth/model/tables/styles/author.ps1 -Dir <dir>
node tools/ground-truth/model/tables/styles/build-deck.ts <dir>
powershell -File tools/ground-truth/model/tables/styles/read.ps1 -Dir <dir>
node tools/ground-truth/model/tables/styles/analyse.ts <dir> --fixture corpus/ground-truth/table-styles.json
npx prettier --write corpus/ground-truth/table-styles.json
node tools/ground-truth/model/tables/styles/write-tables.ts
npx prettier --write packages/model/src/builtin/table-styles.ts packages/validate/src/rules/table-style-ids.ts
```

PowerPoint's object model applies a table style by GUID and cannot list them, so `author.ps1` drives
the Table Styles gallery itself through UI Automation: a visible window, a selected table, each of
the gallery's items invoked in turn and the style read back over COM. It refuses to start while any
deck is open and touches only PowerPoint's own window. Then it applies every GUID it found and saves
the decks, so `ppt/tableStyles.xml` carries PowerPoint's serialisation of all 74. `read.ps1` must run
in a second PowerPoint process: it re-applies every style in two sweeps, which is the second
serialisation the analysis compares against.

The probes are 96 packages in three themes of our own, a table to a slide, each drawn at one pixel
per point and compared region for region with a control: a built-in no file defines, or direct
borders for the grid. The analysis throws where the picture and PowerPoint's object model name two
styles. Every question has one winner and every rival misses: a table draws the style its file
defines under the GUID (11/11 custom, 7/7 redefined), its list's before an inline one's (10/10); else
the built-in of that GUID, in any case (230/230); anything else draws a 1-pt black grid.

**Never judge a file's own styles or embedded fonts by `Slide.Export`.** It draws a copy of the slide
that has neither (38 of 79 tables here), while `Presentation.Export`, the screen, a PDF and the
object model all have both (ADR 0073).

### C9 — the thirteen-part cascade, cell by cell and edge by edge _(added in 4.3)_

```bash
powershell -File tools/ground-truth/model/tables/cascade/author.ps1 -Dir <dir>
node tools/ground-truth/model/tables/cascade/build-deck.ts <dir>
powershell -File tools/ground-truth/model/tables/cascade/read.ps1 -Dir <dir>
powershell -File tools/ground-truth/model/tables/cascade/read.ps1 -Dir <dir> -Tag <tag> -Decks <id>,<id>
node tools/ground-truth/model/tables/cascade/analyse.ts <dir> --fixture
npx prettier --write "corpus/ground-truth/table-cascade*.json"
```

Every built-in over all 64 flag sets on a 5×5 table, on the four shapes a 5×5 cannot show, and in a
second theme; then direct `a:tcPr` fills and borders, merged cells, right-to-left tables, an
`a:tblPr` fill, a third theme of gradients and shadows, and nine decks that put a table's text on
each rung of the text cascade, three of them in placeholders. Five more ask what the first reads
left unscored: dashed direct lines, a short row, diagonals on merged and rtl cells, the table's own
effect list beside `tblBg`'s, and a deck PowerPoint saves again so the analysis can read what it
kept of a covered cell's `a:tcPr`. `build-deck.ts` first searches every table from 1×1 to 6×6 under
every flag set for one that would tell each pair of readings apart, and throws if it finds one the
probes miss; the pairs no table can separate are recorded as indistinguishable.

Two instruments, each checked against the other. COM reports every cell's fill and text, and in full
decks each of its six sides, read through a fresh `Borders` object per side: one object answers
every side with the first it was asked for. Every slide is also exported as a PNG at 4 px a point,
the first of each named deck as a BMP too, and the PNG decoder is held to its twin pixel for pixel.
Across each grid edge's midpoint the analysis reads 32 pixels and compares them, run for run, with
what each reading's lines would paint there. A partly covered pixel counts when it is a blend of its
line over what lies beneath, strictly between the two, because how much of it is covered is the
rasteriser's question (4.4). A dashed edge is also read end to end along its centre, a diagonal at
points each wholly on one candidate line or clear of all, and an edge whose profile a diagonal
crosses is left out. Decoded pixels are cached under the hash of their PNG.

A session reads the control deck first and last. `-Tag` and `-Decks` read only the decks that
changed, in a session of their own, and the analysis holds every read of the control, in every
session, to the first, COM and export byte for byte.

The parts compose in the schema's own order, property by property, for fills (10,519/10,519), text
(49/49) and edges alike. A grid edge draws its owner's line or the highest part's claim on it, and a
translucent part paints alone over `tblBg`, each channel's terms rounded on their own. Direct borders
belong to the cell above or left where its anchor is level with the edge, else to the cell below or
right where its is; a merged cell's bands are its anchor's. A table's text reads the style between
its own list style and `p:otherStyle`, never `p:defaultTextStyle`. `author.ps1` has PowerPoint set
borders, fills and flags itself, so the analysis also knows which cells PowerPoint's own writer puts
them in. A dash is drawn dashed; a padded position owns its edges as an empty cell does; a diagonal
is the anchor's own, across its span, mirrored in rtl; `a:tblPr`'s effect list replaces `tblBg`'s,
and both follow the grid. Two full reads in separate sessions agreed byte for byte on the 10,370
slides both read.

### C10 — how tall a table's rows are, and where a cell's text goes _(added in 4.4)_

```bash
node tools/ground-truth/render/tables/layout/build-deck.ts <dir>
powershell -File tools/ground-truth/render/tables/layout/read.ps1 -Dir <dir> [-Decks <id>,<id>]
node tools/ground-truth/render/tables/layout/analyse.ts <dir> --fixture
```

127 tables set in Courier New, so every width is arithmetic and a model can say where each line of
text belongs before PowerPoint is asked. The object model reports every cell's rectangle and the
EMF export every string's origin, and a probe fits only when all of them do, to 0.13 pt.

A row is as tall as the tallest text in it with its margins, never shorter than `a:tr/@h`, and that
text is measured as a text box's is but for two things: its last line is trimmed as any last line,
and the space before its first paragraph and after its last is dropped. What a cell spanning rows
still lacks goes to the last of them, settled as each row closes. A column is held open by two
points and the side margins of the cells that start and end there. Vertical text never makes a row
taller, and a cell with no `a:txBody`, or a position with no `a:tc`, holds one empty line at 18
points. The frame's own turn, mirror and size are ignored: a table keeps the frame's top corner, the
right one where it runs right to left, and stands upright at its own size in any group.

`analyse.ts --show <probe>` prints one probe beside its prediction. A question whose probes cannot
tell a rival from the rule stops `build-deck.ts` before PowerPoint is opened.

### C11 — where a table's borders start and end, and what is painted when _(added in 4.4)_

```bash
node tools/ground-truth/render/tables/borders/build-deck.ts <dir>
powershell -File tools/ground-truth/render/tables/borders/read.ps1 -Dir <dir> [-Decks <id>,<id>]
node tools/ground-truth/render/tables/borders/analyse.ts <dir> --fixture
```

C9 settled which line each edge of the grid draws. C11 asks what is drawn with it, and reads the
answer whole: an EMF holds every polygon and stroke in the order it was painted, so a model predicts
the list of figures, and a probe fits when both lists agree corner for corner and in order. 149
tables, 17 questions, in two files in `corpus/ground-truth/table-borders/`: `lines.json` for what a
line is, and `order.json` for what is painted over what.

Neighbouring edges are one stroke only where their pens are _written_ alike: an explicit
`cap="flat"` beside a pen that leaves it out is a second stroke. A stroke that stops at a grid point
runs on by half the widest line crossing there; where two widths meet in one line the wider runs on
and the narrower is cut back. A dash is counted from the stroke's lengthened start, or from under its
head. An inset pen's dashes, caps and heads are those of a pen twice as wide, as C13 finds of a
shape's. Inner verticals are painted first, then inner horizontals, the first side, the other, the top,
the bottom, and the diagonals, with the borders that have a gradient after all of them. The texts come
last, row by row and the right one first, which in a right-to-left table is the first column's. A
gradient's angle is the slide's, whichever way its border runs.

Three things about the instrument cost a reading each. **A figure inside a path bracket paints
nothing**: it is a clip. **Round-capped dashes are filled paths**, not strokes. And **a gradient is
strips**, which a clip lets run a unit past the figure they fill.

### C12 — what a pixel shows of a table _(added in 4.4)_

```bash
node tools/ground-truth/render/tables/pixels/build-deck.ts <dir>
powershell -File tools/ground-truth/render/tables/pixels/read.ps1 -Dir <dir> [-Decks <id>,<id>]
node tools/ground-truth/render/tables/pixels/analyse.ts <dir> --fixture
```

Twelve tables to a slide, exported at five widths, which takes ten seconds to read. 284 probes,
17 questions. `models.ts` draws C11's strokes through `lib/raster.ts`, the PNG export's own way of
sampling, and a probe fits when **no pixel of any of its pictures** differs by more than rounding.
Each deck has a fixture of its own in `corpus/ground-truth/table-pixels/`.

A plain pen of a pixel and a half or less is drawn one pixel wide, whatever its cap and rails, with a
point half a pixel long at each end. One with dashes or heads keeps its own width. A border is
antialiased where it lies, by eight samples across and four down from the pixel's corner, which is
the partial coverage C9 left open. A fill takes the pixels whose centre it covers.

A border's heads are sized from its pen as it is written, at every scale: an open arrow whatever the
pen is, a filled head from two units at least. PowerPoint counts its thinnest pens in that unit, which
is 2²⁴ ten-thousandths of an EMU or 0.132 pt. Up to one unit a border with dashes or heads is one
pixel wide at every scale, and its dashes are counted in the unit. A line with a gradient or a
pattern, and a diagonal, have a shape's heads.

A diagonal is no border but a shape's line: its pen is whole pixels wide, an odd one half a pixel
down and right, as F3 found of shapes, and its ends lie a whole number of pixels from the table's
corner. A line with a gradient or a pattern lies the same way, as wide as it is written, so one of
no width is not drawn, and is painted over every line of one colour. Such a line with an inset pen
counts its dashes in half its width and has no square caps; under a round one PowerPoint cuts a wedge
out of it from end to end, which no probe here asks.

A pattern starts at the slide's corner whatever it fills: fourteen tables, shapes and lines, turned,
mirrored, scaled and grouped, all draw one unmoved grid. That is also how the 54 tiles C3 read at
each shape's corner became tiles that start at the slide's.

Two ladders of tables a few EMU apart find how a corner is rounded: a line's goes to the nearest
1/256 of a pixel and then to the sixteenth at or past it, a fill's to the nearest sixteenth. Where a
corner lies within a few single-precision steps of the turn PowerPoint keeps it either way, so such
a picture is scored both ways and left out of the fixture.

### C13 — how a line meets its arrowhead, its caps and its dashes _(added in 4.4)_

```bash
node tools/ground-truth/paint/line-ends/build-deck.ts <dir>
powershell -File tools/ground-truth/paint/line-ends/read.ps1 -Dir <dir>
node tools/ground-truth/paint/line-ends/analyse.ts <dir> --fixture
```

C4 read an arrowhead's width and length off a picture. C13 reads the head itself, as the polygon the
EMF holds, and the line it was fitted to. 569 lines answer 29 questions. 212 of them are read from the
EMF, each fitting only when every figure painted of it is where the model puts it, corner for corner
and in order; 357 are asked of pixels, exported at a pixel to the point, which `pixels.ts` predicts
through `lib/raster.ts` as C12 does. The fixture is five files in `corpus/ground-truth/line-ends/`:
`figures.json`, `pixels.json`, `thin.json` for pens of a pixel and less, `inset.json` for a pen of
`algn="in"`, and `curved.json` for one along a curve.

The line stops **inside** its head, and the head points away from where the line leaves a circle
about its end whose radius is the head's own reach, which no rival — the tangent, the head's far
edge, the cut — gets right on more than 6 of 15 bends. Dashes are counted from the cut. The first
open path of a shape takes the head at its start and the last the one at its end. A closed outline's
dashes begin with its last edge, not its first point.

**A shape's box is put on whole pixels and its geometry drawn in that**, so a bend inside the box lies
between them. A shape turned by other than quarters lies where it is turned to, its line as wide as it
is written. A line under a pixel and a half wide is what a square on its corner sweeps, as C12 finds of
a table's diagonal, curves and closed outlines too: but not one with a head or dashes, nor one turned
by other than halves.

**An inset pen is one side of a pen twice as wide**: the right one, by the way the line runs before its
shape is mirrored, so inside an outline that goes round to the right and outside any other. Its heads,
dashes and caps are the wider pen's. PowerPoint also draws an outline that turns one way at every
corner a pixel larger each way under such a pen, which is F3's one pixel up, and leaves any other alone.

**A curve is cut into chords first**, and all of that is done to the chords. PowerPoint goes along it in
steps, halved until the curve bends a quarter of a pixel or less, and cuts how far a step goes down to
1/1024 of a sixteenth of a pixel at each halving. A round join has no corner where two chords turn by
less than 8.11 degrees.

Two traps. **A dash that ends exactly on a corner** is on either side of it by a sum's rounding, so no
probe may ask it. And **a closed preset of no height** is not flat to PowerPoint, which draws its two
sides a pixel apart; a custom geometry with the same corners is.

### C14 — what PowerPoint writes when one cell is edited _(added in 4.4)_

```bash
node tools/ground-truth/model/tables/edits/build-deck.ts <dir>
powershell -File tools/ground-truth/model/tables/edits/author.ps1 -Dir <dir>
node tools/ground-truth/model/tables/edits/analyse.ts <dir> --fixture
```

An editor's answer is markup, so the question is asked in markup: PowerPoint opens a deck of 137
tables, makes one edit to one cell of each, and saves before and after. `models.ts` says what each
reading of the edit would have left there, and `analyse.ts` throws where an edit changed anything but
one cell. The two saves of both passes take thirteen seconds.

`replay.test.ts` holds the site's editor to the same 137 answers, and to the rules on a thousand random
edits of random cells. `verify-edits.ts` asks the question the other way round: it writes the 137 cells
as our editor leaves them, `author.ps1 -Deck ours -NoEdit` has PowerPoint open and save them, and each
table must hold what it holds after PowerPoint's own edit.

### C15 — what a picture's border goes round _(added in 4.4)_

```bash
node tools/ground-truth/paint/picture-borders/build-deck.ts <dir>
powershell -File tools/ground-truth/paint/picture-borders/read.ps1 -Dir <dir>
node tools/ground-truth/paint/picture-borders/analyse.ts <dir> --fixture
```

A border lies outside its picture, and only a rectangle's was ever measured. C15 cuts 392 pictures to
every preset and to custom paths, and reads the lines PowerPoint drew its pen along out of the EMF, corner
for corner and in order. Seven questions. The pen goes along the outline of what the picture holds
together with its own lines, half the pen to both sides. It needs `packages/geometry/dist`.

Where an arc brings a run back to its start, PowerPoint's arithmetic can leave a side of next to nothing,
and its pen turns a corner there. Twelve probes have one, and say which way it `leaves`.

### C16 — what an effect is worked out of _(added in 4.4)_

```bash
node tools/ground-truth/paint/effects/build-deck.ts <dir>
powershell -File tools/ground-truth/paint/effects/read.ps1 -Dir <dir>
node tools/ground-truth/paint/effects/analyse.ts <dir> --fixture
```

C4 blurred one opaque box. C16 puts 28 drawings, each of which paints more or less than its box, under
one effect or two, and reads the rectangle each is seen in: 250 probes, 14 questions, thirty seconds.
The effect looked for is red and the rest black, so that one of two can be read alone, and a shadow is
thrown clear of everything. Three questions are of strength, and read colours along a row.

`growth.ts` works a glow's and a soft edge's edge out pixel by pixel, by ECMA-376's recipe for
`a:alphaOutset` and by the two rivals: as a disc moves it, and as a square does. **A box cannot tell the
three apart**, because the rectangle it is seen in is the same by all of them: a diamond, a triangle and
an oval do.

Six probes are marked `isWider`: PowerPoint cuts a blur that does not grow to more than is painted there,
and no reading tried says to what.

### F2 — what the export does at another width _(added in 3.11)_

Every stroke rule the renderer holds was measured at one or two export widths, and one width cannot
say whether a hairline is one device pixel or half a point. F2 exports the same seven slides at
120, 240, 480, 960, 1200, 1920 and 3840 pixels wide — a thumbnail to 4 px/pt, and 1.25 so a 6-pt
tile lands between pixels — each twice, and scores every candidate reading against every width.

```bash
node tools/ground-truth/render/zoom/build-deck.ts <dir>
powershell -File tools/ground-truth/render/zoom/read.ps1 -Dir <dir>
node tools/ground-truth/render/zoom/analyse.ts <dir>
npx prettier --write corpus/ground-truth/zoom.json
node tools/ground-truth/render/zoom/write-tables.ts
```

There is no `author.ps1`: nothing here needs PowerPoint to author. `probes.ts` refuses at build
time any two readings no width in the list could separate, and `analyse.ts` throws unless exactly
one reading per family fits every case — which is how the marker family grew from four readings to
eight and the width list grew by 1200. What it settled: a `w="0"` line is one device pixel at
every width and every angle; a stroke is drawn at `round(w·s)` whole pixels, never under one; a
dashed hairline is solid; a triangle head is a 10-pt vector head on any line of two points or less
and five whole-pixel pens above it; a picture border stays outside its frame, and its one reading
of where — the inner edge on the rounded frame edge — is the one-width view of what F3 below
measured at four; the 6-pt pattern tile holds from 960 up but its coverage does not; and a 16:9
slide asked for 120 by 68 is stretched, not letterboxed. ADR 0054.

### F3 — where an edge lands on the device grid _(added in 3.11)_

F2 said a whole-pixel stroke is crisp from 240 px up, and one picture border said its edge snapped
half up; neither said which coordinate snaps, which way, or what an odd pen does that an even one
does not. F3 draws strokes, fills, outlines, pictures, inset strokes, line ends and the shapes
that are not rectangles at up to four sub-pixel offsets, exports the ten slides twice at fourteen
widths — F2's seven, and seven that are not all of a whole number of dots per inch, a whole-pixel
height and an eighth of a pixel per point — and reads the coverage profile across every edge. A
model here predicts a profile, not a number, so an antialiased reading and a snapped one are
scored on the same rows; the rule is read from the six widths that are an eighth with a whole
height, and every other width is scored against it.

```bash
node tools/ground-truth/render/snap/build-deck.ts <dir>
powershell -File tools/ground-truth/render/snap/read.ps1 -Dir <dir>
node tools/ground-truth/render/snap/analyse.ts <dir>
npx prettier --write corpus/ground-truth/snap.json
node tools/ground-truth/render/snap/write-tables.ts
```

What it settled, 3388 cases with none excluded: an axis-aligned stroke's centre rounds half up to
the grid and an odd pen then sits on pixel centres, half a pixel on, so the pen is crisp whatever
the offset — on lines, rectangles, an L-shaped custom outline, a triangle's base and a rectangle
turned a quarter alike; a pen of an exact half pixel rounds up at 240, 480, 960 and 1920 and down
at 1200, and no integer-EMU width is a half at 3840; a fill edge and a picture edge round half up;
a flat line end follows its pen; a picture border sits half its true width outside the rounded
frame edge, antialiased; an `algn="in"` stroke is the pen a device pixel outside the rounded
frame edge and the rest inside; a slanted line is snapped at its endpoints and antialiased between
them; a curve follows the same rule with a quarter-pixel bias the curve rasteriser adds. Where the
rule stops is in the file too: off the powers of two an exact half's width and parity round apart
(1040 and 1120, whole dots per inch that are not an eighth, and 1200), a fractional height keeps
the columns and moves the rows by the stretch in quarter-pixel steps (120, 1000, 1320), and a
fractional dots per inch (1008, 1100, 1184) is a resampled render that snaps no row. ADR 0054.

### T5 — bullets, fields and script runs _(added in 3.5)_

The cheap half first again, and it settled three whole vocabularies before a probe existed.
`tools/ground-truth/text/bullets/author.ps1` walks `PpNumberedBulletStyle` from 0 to 47 and saves: 0 to 40 are accepted and
each writes its own `a:buAutoNum/@type`, so the 41 scheme names and their order are PowerPoint's own
rather than a transcription. The same script settles that `a:buChar/@char` keeps a private-use code
point verbatim, that "use the text's colour" is expressed by writing **nothing**, that a numbered
list carries **no `startAt` anywhere** — the numbers are computed at layout time and are in no file —
and that a field's cached `a:t` is discarded on open.

```bash
node tools/ground-truth/text/bullets/build-deck.ts <dir>
powershell -File tools/ground-truth/text/bullets/read.ps1 -Dir <dir>
node tools/ground-truth/text/bullets/analyse.ts <dir> --fixture corpus/ground-truth/bullets.json
npx prettier --write corpus/ground-truth/bullets.json
node tools/ground-truth/text/bullets/write-tables.ts
```

**The instrument is new, and it is the point.** `Slide.Export(path, "EMF")` records PowerPoint's own
GDI calls, so a bullet comes back as the characters `ExtTextOutW` was given, with the face, size and
colour it was given them in. Every earlier experiment here fitted a model to a measurement; this one
mostly reads the answer. `a:buAutoNum type="romanLcParenBoth"` at 4 is `"(iv)"` because that is the
string in the file PowerPoint wrote, not because `(iv)` scored better than `(iiii)`.

Five things about the rig worth copying rather than rediscovering:

- **PowerPoint refuses the SVG filter by name** and exports EMF and WMF happily. EMF is the one with
  32-bit coordinates and `ExtTextOutW` rather than the ANSI-only original.
- **GDI splits a run at digit and script boundaries.** The marker `#1925#` comes back as three
  records — `"#"`, `"1925"`, `"#"` — so a record-level marker test matches nothing. The stream has to
  be flattened to one character per entry and the markers found in the concatenation. The first
  version of the analysis lost every field probe silently, because a rendered date splits at every
  slash.
- **Some text is not text.** `ETO_GLYPH_INDEX` means the record holds glyph ids, and PowerPoint sets
  it for everything it shapes — the two Arabic autonumber schemes, and four of the sixteen field
  locales. Reading those as characters gives a confident wrong answer for two of forty-one schemes,
  so the flag is carried and those rows are scored differently or not at all.
- **Keep a second instrument for what the first cannot see.** A picture bullet draws no text at all,
  so `Paragraphs(i).BoundLeft` is its only measurement; a field in a complex script is only readable
  through `TextRange.Text`.
- **One instant cannot tell a component from a coincidence.** Turning a rendered date back into a
  format pattern round-trips perfectly and is still wrong: the Umm al-Qura year 1448 derived as
  `h448` because the hour was one o'clock. Three guards were each paid for by a wrong answer that
  looked right.

Nine of the 44 packages are hostile and each is alone in its file; all nine were repaired, which is
the finding — `startAt` outside 1..32767 and `buSzPct` outside 25000..400000 are values PowerPoint
rewrites rather than reads.

### T6 - the text frame _(added in 3.6)_

```bash
powershell -File tools/ground-truth/text/frames/author.ps1 -Dir <dir>
node tools/ground-truth/text/frames/build-deck.ts <dir>
powershell -File tools/ground-truth/text/frames/read.ps1 -Dir <dir>
node tools/ground-truth/text/frames/analyse.ts <dir> --fixture corpus/ground-truth/frames.json
```

Where a block of text sits inside a shape, how far in from each edge, and which way it runs.
601 probes over 50 packages, 21 questions, each fitting exactly one candidate.

**Every question is a difference between two probes that differ in one attribute.** `BoundWidth`
overstates an advance by about 5pt - a centred `Ag CJK` at Arial 18 sits where a 61.0pt advance
puts it while reporting 66.0 - so the control probe carries the unknown and the difference cancels
it. `BoundHeight` is exact and the `control` family keeps checking that.

**Two of the five anchoring values are unreachable from any user interface.** PowerPoint answers
`msoAnchorTopBaseline` with "The specified value has been deprecated", so `just` and `dist` had to
be read off the layout rather than authored. They are bottom anchoring, and they stretch nothing.

**`lfEscapement` is always zero.** The experiment was designed around it and PowerPoint rotates
with a world transform instead; the `@`-prefixed face name and the per-glyph record count carry
the vertical answer in its place.

## The layout

One directory per experiment, grouped by **the package the experiment answers for**. That is the
only organising principle that says anything useful here: an experiment exists to produce a fixture,
and the fixture exists for one package.

```
lib/                     the harness every experiment shares
  zip.ts                 a small ZIP reader/writer, deliberately not @pptx-studio/opc
  pptx.ts                writes a minimal PresentationML package by hand
  sheet-pptx.ts          a package builder with more than one master and layout
  bmp.ts                 sample a pixel out of PowerPoint own bitmap export
  png.ts                 the same out of its PNG export, palette images included
  emf.ts                 enough of EMF to read what PowerPoint drew, in text
  raster.ts              the PNG export's sampling, so a model can say what each pixel is

fonts/                   -> packages/fonts (phase 8)
  format/                sfnt.ts, eot.ts - the containers, read and written
  embedding/             experiments A and B

paint/                   -> packages/paint
  colour/transforms/     C   - 214 swatches: tint, shade, lumMod, satMod
  colour/bases/          C2  - 259 more: the six bases, alpha, clrMap, percentages
  fills/                 C3  - 182 probes: gradients, the 54 tiles, 15 hostile
  lines/                 C4  - 213 probes: dashes, caps, joins, compound lines
  line-ends/             C13 - 569 probes: heads, the cut, caps, dashes, thin and inset pens, and pixels
  picture-borders/       C15 - 392 probes: what the border of a picture goes round
  effects/               C16 - 250 probes: what shadows, glows, blurs and soft edges are worked out of

model/                   -> packages/model
  sheets/                C5  - 114 probes: matching, inheritance
  tables/grid/           C7  - 82 probes: the occupancy grid, row heights, column widths
  tables/styles/         C8  - the 74 built-in styles, and 96 probes: which style a table draws
  tables/cascade/        C9  - 10,505 slides: which parts reach a cell, and which wins
  tables/edits/          C14 - 137 edits of a cell, as PowerPoint saved them
render/                  -> packages/render-*
  transforms/            C6  - 67 probes: group maps, turns, compositing
  tables/layout/         C10 - 127 probes: row heights, column floors, where a cell's text goes
  tables/borders/        C11 - 149 probes: a border's ends, dashes, rails, inset pens, and the order of paint
  tables/pixels/         C12 - 284 probes: thin pens, heads, coverage, corners, diagonals, gradients, fills, patterns
  text/                  T8  - 160 probes: the turn, the baseline, alignment, rules

text/                    -> packages/text
  cascade/               T1  - which of the nine claimed sources is read, in what order
  metrics/               T2  - 2091 probes: the line box, spacing, kerning, tracking
  line-breaks/           T3  - where a line breaks, and what kinsoku does to it
  autofit/               T4  - 3521 probes: the ladder, and what a last line measures
  bullets/               T5  - 6849 probes: 41 schemes, PUA bullets, fields, script runs
  frames/                T6  - anchors, insets, vertical text, a:br, endParaRPr

fonts/                   -> packages/text/src/fonts, packages/fonts, packages/cli
  format/                A   - what PowerPoint writes into ppt/fonts/*.fntdata
  embedding/             B   - whether PowerPoint renders an EOT we built
  substitution/          T7  - 159 probes: which face a run is actually drawn in
  metrics/               T13 - 698 probes: the box and its rounding, kerning, widths, the baseline
  real-faces/            T14 - the same reader, on faces nobody built for it

fixtures.test.ts         the committed answers, as assertions CI can run
```

Every experiment has the same file names for the same roles, and only the ones it needs:

| file              | what it is                                                            |
| ----------------- | --------------------------------------------------------------------- |
| `probes.ts`       | the probe table: what is asked, and why each probe is there           |
| `build-deck.ts`   | writes the probe packages and the `*-inputs.json` describing them     |
| `build-fonts.ts`  | writes the probe fonts to a directory, for an experiment on real ones |
| `author.ps1`      | makes PowerPoint author the same thing, so it names its own values    |
| `read.ps1`        | reads the decks back over COM, and exports what is needed             |
| `models.ts`       | the rules and their rivals, as functions of a probe                   |
| `analyse.ts`      | scores the candidate models and emits the fixture                     |
| `write-tables.ts` | turns the fixture into a table a package ships                        |
| `score.ts`        | the verdict as a pure function, where the experiment is also a gate   |
| `verify-*.ts`     | puts what we made of the same probes to the same question             |

`analyse.ts` throws rather than emitting a fixture it cannot fit perfectly. That is the point of
the whole directory: a model that scores 46 of 46 is a finding, and one that scores 45 is a
question nobody has answered yet.

### T8 — where the glyphs go _(added in 3.8)_

3.1 to 3.7 settled where a _line_ goes. T8 asks the drawing questions: which way a mirrored shape's
text faces, where in the line box the baseline sits, what an underline is a fraction of.

```bash
node tools/ground-truth/render/text/build-deck.ts <dir>
powershell -File tools/ground-truth/render/text/read.ps1 -Dir <dir>
node tools/ground-truth/render/text/measure-in-browser.ts <dir>
node tools/ground-truth/render/text/analyse.ts <dir> --fixture corpus/ground-truth/text-rendering.json
node tools/ground-truth/render/text/write-tables.ts
pnpm build && node tools/ground-truth/render/text/verify-render.ts <dir>
```

The instrument is the EMF, and further into it than any experiment before: `EMR_EXTTEXTOUTW` under
`TA_BASELINE` gives the baseline as a number, the world transform in force gives the angle and its
determinant says whether the glyphs are mirrored, and `offDx` gives every character's advance.

Three things about the rig are worth copying rather than rediscovering:

- **Track `EMR_SAVEDC` and `EMR_RESTOREDC`.** Without them the world transform accumulates across
  drawing calls and every text record after the first reports an origin twice too far from the page
  corner. It looks like a finding.
- **A rotated frame must fit the page.** The first run put a 600 x 240pt frame near the top left;
  turned 90 degrees it hangs off the slide, and four probes exported no ink at all — which reads as
  "PowerPoint drew nothing" rather than "the export clipped it". The turn questions now use a
  400 x 160 frame centred on the slide, whose half-diagonal fits at every angle.
- **Off a quadrant there is no text record.** PowerPoint draws the glyphs as filled paths, so a 30
  degree probe's angle has to be fitted from where the ink's centre landed - and the ink box's
  _extents_ are the same at an angle and its negation, so it is the offset from the frame centre
  that separates 30 degrees from 330.

`verify-render.ts` is the other half, and the one that matters: it loads the same seven packages
through `opc` and `model` in a real Chromium, lays each probe out with `render-svg`, and compares
every line box against the one PowerPoint reported. 415 of 423 land within a tenth of a point; the
eight that do not are the left edge of a centred or right-aligned line, carrying T2's measured
browser disagreement whole.

### T13 — what a font-table reader must do to agree with the browser _(added in 3.10)_

The only experiment here that never opens PowerPoint. `pptx-studio render` measures text in Node,
where there is no canvas, so it reads the face's own tables instead — and every one of those reads
has more than one plausible source. **No real font can say which is right**, because a real font's
`hhea`, `usWin` and `sTypo` metrics are the same numbers. So the probes are fifteen fonts built to
disagree with themselves on purpose, loaded into Chromium as data URIs under family names that exist
nowhere. Twelve are on a 1000 em; the last three are on a 2048, a 2000 and a 2560 em, so that the
box lands off the pixel and the browser has to say how it rounds. Each carries a one-instruction
font program, so FreeType hints it natively rather than autohinting its advances.

```bash
node tools/ground-truth/fonts/metrics/measure-in-browser.ts <dir>
pnpm exec turbo run build --filter=@pptx-studio/cli... --force   # analyse scores the built reader
node tools/ground-truth/fonts/metrics/analyse.ts <dir> --fixture corpus/ground-truth/font-metrics.json
pnpm exec prettier --write corpus/ground-truth/font-metrics.json
```

Four answers, each with every rival scored:

- The font bounding box is **`OS/2.usWinAscent`/`usWinDescent`**, and **`sTypoAscender`/`sTypoDescender`
  when `fsSelection` bit 7 is set**, each side **rounded half up to a whole pixel** at the size it is
  read — 30/30, where reading `usWin` alone scores 28, `sTypo` alone 14, and `hhea`, which is the
  first thing anyone reaches for, scores 12. Only the 2048, 2000 and 2560 em probes separate the
  roundings: the exact fraction scores 25, ceil 29, half up on the em ratio held as 16.16 fixed
  point 28 (which is CoreText's rounding, and not DirectWrite's or FreeType's), as does the ratio
  held in single precision, half-to-even 27, floor 26 and Blink's Linux borrow-from-the-ascent 28.
- Pair kerning comes from **GPOS when the font has a `kern` feature, and the legacy `kern` table
  otherwise** — 90/90. The font that carries both, saying −200 in one and −100 in the other, is the
  only probe that can separate them: preferring the legacy table scores 84.
- A width is **each glyph advance truncated to 1/65536 px, plus each kern adjustment rounded to the
  same step** — 540/540, against 234 for exact float arithmetic and 530 for truncating both. The
  advance is linear in size to within 1.04e-4 px on these probes under DirectWrite; a face on
  Linux is rounded per glyph instead, which is T14's finding.
- The ideographic baseline is **the `BASE` table's `ideo` coordinate for the `DFLT` script, and the
  face box descent as the browser rounded it where the font names none** — 38/38, against 34 for
  the unrounded descent and 30 for the rounded descent alone. Chromium reads `DFLT` and no other
  script, does not fall through to one when `DFLT` is absent, and hands back a coordinate outside
  the em unchanged.

`analyse.ts` throws rather than emit a fixture where two readings tie, and it scores the reader in
`packages/cli/dist` rather than a copy of its logic, so the fixture is a statement about the shipped
code.

### T14 — the same reader, on faces nobody built for it _(added in 3.10)_

`metrics/` asks with fonts built to disagree with themselves; `real-faces/` asks with the faces a
machine has. That is the half T13 cannot reach: class-based GPOS kerning, GSUB ligatures, `hmtx`
tables with thousands of entries, and a `unitsPerEm` that is not a round 1000. Eleven samples across
seven scripts at six sizes, against every face in the directories named on the command line.

```bash
pnpm exec turbo run build --filter=@pptx-studio/cli... --force   # the reader it scores
node tools/ground-truth/fonts/metrics/build-fonts.ts <probes>      # T13's fifteen, as files
node tools/ground-truth/fonts/real-faces/measure-in-browser.ts <dir> --font-dir <fonts> --font-dir <probes>
node tools/ground-truth/fonts/real-faces/analyse.ts <dir> --summary <dir>/summary.md
```

The probe directory is what makes the face-box table decidable on a runner whose own faces agree
with themselves: `split` separates the three tables by 100 px under any rasteriser, `split-usetypo`
is the one face on `macos-latest` that can show CoreText ignoring `fsSelection` bit 7, and
`split-2560` puts `hhea` on the half so the rounding is asked of the rasterisers that read it.

Nothing here is committed as a fixture. A digest over whatever fonts a runner happens to carry would
be red the week the image changes its font package, so the answer is a job artifact and the number
is dated in the ADR instead. `--font-dir` is required and there is no system fallback: the job says
which faces it read.

Latin, Cyrillic, Greek, Hebrew and CJK are gated at 1e-4 relative — a fifteenth of the 0.149% by
which the same browser disagrees with PowerPoint in T2. Arabic, Devanagari and the `liga`
substitutions are **recorded rather than gated**, because the reader sums unshaped advances and a
shaper does not; that ratio is what turns "no shaping" from a caveat into a number. No gated sample
contains an `f`, since `liga` is on by default in `measureText` and would otherwise score the reader
against a shaper it never claimed to be.

## Where an experiment reads the browser too

`fonts/substitution/measure-in-browser.ts` (T7), `text/metrics/measure-in-browser.ts` (T2) and
`render/text/measure-in-browser.ts` (T8) ask Chromium the same questions PowerPoint answered,
because for anything the product measures at run time the browser's answer is the one that ships.
T7's whole detector question can only be scored there: PowerPoint has no opinion about whether
`document.fonts.check` works. T8's decoration question is the same shape from the other side — it
reads Chromium's own `text-decoration` off a screenshot, and the answer is that it agrees with
PowerPoint on none of eight faces, which is why both rules are drawn as geometry.

T13 goes further and asks **only** the browser. Its subject is what a second measurement engine has
to do to agree with the first, and PowerPoint is not a party to that question.

## Driving PowerPoint

From PowerShell, via COM. Two things that cost time:

- `Presentation.SaveAs(path, format, EmbedFonts)` — the third argument is
  `MsoTriState`, and passing `msoFalse` there is how you save a deck with no
  embedded fonts while believing you asked for some.
- PowerPoint has **no** `SaveSubsetFonts`. That is Word's API. The setting lives
  in `p:presentation/@saveSubsetFonts` in the file, which is the right place to
  change it anyway — it does not touch the machine's settings.
