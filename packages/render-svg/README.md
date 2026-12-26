# @pptx-studio/render-svg

A slide to SVG: transforms, geometry, fills, strokes and effects, as a string.

```ts
import { PartStore } from '@pptx-studio/opc';
import { loadDocument } from '@pptx-studio/model';
import { renderSlide } from '@pptx-studio/render-svg';

const store = PartStore.open(bytes);
const deck = loadDocument(store);
const svg = renderSlide(deck.slides[0], deck.slideSize, { width: 1920 });
```

**A string, and only a string.** Nothing here touches the DOM, so the same call
works in a tab, in a Web Worker and in Node. Text is the one part that needs to
measure something: pass `text: false` for geometry alone, pass a `measurer` of
your own, or let it default to `OffscreenCanvas`. `@pptx-studio/cli` supplies a
measurer that reads the font's own tables, which is how `pptx-studio render`
draws text in Node with no browser at all — see
[ADR 0042](../../docs/adr/phase-3-text/0042-rendering-without-a-browser.md).

Pictures need an `r:embed` resolved against the rels of the part the fill was
written in, which only the caller can do; pass `media` and they are embedded as
`data:` URIs so the document stands alone.

Sub-phase 2.10. Everything below was measured against Microsoft PowerPoint rather than argued from
the standard; the fixture is `corpus/ground-truth/transforms.json`, the experiment is C6 in
`tools/ground-truth/`, and the reasoning is `docs/adr/phase-2-geometry-and-paint/0025-renderers-geometry.md`.

Almost everything hard about drawing a slide is a transform, and almost every transform rule in
DrawingML is either unwritten or written misleadingly. This package is where those rules live.

## A flip happens before a rotation

`a:xfrm` carries `@rot`, `@flipH` and `@flipV` and says nothing about the order they compose in. The
two readings are not equivalent — for any reflection `F`, `F R(t) F = R(-t)`, so `R(t) F` and
`F R(t)` differ by the **sign of the angle**.

PowerPoint answered it in writing. Take a shape already rotated 30 degrees, ask it to mirror the
shape, and read back what it saved:

```xml
<!-- before: rotated 30 degrees -->
<a:xfrm rot="1800000"><a:off …/><a:ext …/></a:xfrm>

<!-- after Flip Horizontal -->
<a:xfrm rot="19800000" flipH="1"><a:off …/><a:ext …/></a:xfrm>
```

`19800000` is **minus** thirty degrees. Only a renderer that mirrors first has to negate the angle to
reproduce a mirrored figure; one that rotates first would have written `+30`. Same answer at 45, 120
and 200 degrees, on both axes, and again in the positions of a mirrored group's children — where the
two models put a child 80 points apart and PowerPoint picked the flip-first one.

Both flips at once left the angle **unchanged**, which is the same fact from the other side:
`flipH flipV` is a half turn, and rotations commute.

So the emitted transform is

```
translate(centre) rotate(deg) scale(±1 ±1) translate(-half)
```

which SVG applies right to left, putting the mirror innermost.

## A group's children are written in their own coordinate system

```
x_slide = off.x + (x_child − chOff.x) × (ext.cx / chExt.cx)
```

with the two axes independent. Scored over 46 measured positions:

| rule                 | right |
| -------------------- | ----- |
| **the above**        | 46/46 |
| ignoring `ext/chExt` | 36/46 |
| ignoring `chOff`     | 7/46  |

Dropping the scale factor is the one to fear. It is right on three quarters of the probes, and it is
right on every group nobody has resized — which is every group until a user drags one. PowerPoint's
own resize is what separates them: it changes the group's `ext` and leaves both `chExt` and every
child untouched, so a fresh group and a stretched one differ in exactly one number.

Three zeros, and they do not mean the same thing:

| written                   | means                                           |
| ------------------------- | ----------------------------------------------- |
| `chExt` of 0 on an axis   | that axis is **not scaled**                     |
| `ext` of 0 on an axis     | genuinely zero — the children have no width     |
| no `chOff`/`chExt` at all | `chOff = 0`, no scaling — **not** `chOff = off` |

A negative `chExt` is a broken file: PowerPoint repairs it on open.

## A rotated child in a group that scales the axes differently

There is no honest answer. The true image of a rotated rectangle under `diag(sx, sy)` is a
parallelogram, and `a:xfrm` holds an offset, an extent, an angle and two mirrors — there is nowhere
to put a shear. So PowerPoint approximates, and what it does is snap the child's angle to the
nearest quadrant and, when that quadrant is a quarter or three quarters of a turn, hand the child's
width the group's **vertical** factor and its height the horizontal one.

Measured at eighteen angles. The rounding is the part worth having:

| angle              | swapped |
| ------------------ | ------- |
| 0, 15, 30, 44      | no      |
| 45, 46, 60, 75, 90 | **yes** |
| 135, 180           | no      |

At 45 it swaps and at 135 it does not, so the tie goes upward both times — and `|sin| > |cos|`, the
form anyone writes first, is wrong at one end or the other. The centre stays where a plain scaling
would put it, and the angle is carried through untouched.

## A group's own fill is never painted

Measured: a `p:grpSp` with a solid fill, over a rectangle no child covers, shows the slide behind it.
A group's fill exists only to be asked for.

## `a:grpFill` is a slice, of a rectangle nobody writes down

Not `a:noFill`, and not a copy either. A `grpFill` child shows the enclosing group's fill laid out
over **the bounding box of everything that group contains** — not over the group's own `off`/`ext`,
which is what the file makes obvious and what is wrong.

A group declaring `off.x=100 ext.cx=600`, holding two children at 150..250 and 550..650, lays its
ramp over exactly **150..650**. Solved from the bitmap on four arrangements, including a vertical
ramp and three levels of nesting. A sibling that does not use `grpFill` still counts; a sibling
outside the group's declared rectangle still counts. A `grpFill` that reaches no group paints
nothing.

## A group does not scale the strokes inside it

A 4pt outline in a group stretched to double width is still 4pt — confirmed through the object model
and again in the pixels.

## `@showMasterSp` hides everything inherited

Its name says master and it means _above_. On a slide it hides the layout's furniture as well as the
master's; on a layout it hides the master's:

| slide `showMasterSp` | layout `showMasterSp` | master | layout | slide |
| -------------------- | --------------------- | ------ | ------ | ----- |
| absent               | absent                | shown  | shown  | shown |
| `0`                  | absent                | hidden | hidden | shown |
| absent               | `0`                   | hidden | shown  | shown |
| `0`                  | `0`                   | hidden | hidden | shown |

Placeholders are not part of it: a master placeholder and a layout placeholder that no slide shape
matched were invisible in all four cases.

## A table's borders are strokes of its grid

A row is as tall as its tallest cell's text and margins and never shorter than `a:tr/@h`. A column
is no narrower than its cells' side margins and 2 pt. The size, the turn and the mirrors written on the
table's frame change nothing.

A border is not the edge of a cell. Neighbouring edges whose pens are written alike are one stroke
along a line of the grid, and where two widths meet in it the wider one runs on. The fills are painted
first, then the inner borders, the upright ones under the level ones, then the sides, the top and the
bottom, then the diagonals, then every border with a gradient or a pattern, and the text last.

Measured on 560 tables: `corpus/ground-truth/table-layout.json`, `table-borders/` and
`table-pixels/`, and
[ADR 0070](../../docs/adr/phase-4-tables-and-smartart/0070-a-tables-borders-are-strokes-of-its-grid.md).

## A line stops inside its head

PowerPoint cuts a line inside its arrowhead, counts its dashes from the cut, and points the head away
from where the line leaves the head's reach. An SVG marker does none of the three, so a head is a path
of its own here.

An inset pen, `algn="in"`, paints the right half of a pen twice as wide: right by the way the line
runs, which is inside an outline that goes round to the right and outside any other. It is drawn as
a filled band.

At a width you name, an open line is drawn in its shape's box on that picture's whole pixels, and one
a pixel wide has as much ink as PowerPoint gives it. A path that lies on those pixels carries
`data-device`, and a head `data-head`; pens and their dashes are as wide as that picture's pixels
make them. So draw a slide again for another width, and do not scale it.

A picture's border lies outside the picture: its pen goes along the outline of what the picture and
its own lines cover, so a hole is lined on its inside too.

Measured on 569 lines and 392 pictures: `corpus/ground-truth/line-ends/`, `picture-borders.json`, and
[ADR 0071](../../docs/adr/phase-2-geometry-and-paint/0071-a-line-stops-inside-its-head.md).

## An effect is worked out of all that is painted

A shadow, a glow, a blur or a soft edge is of everything a shape paints: the half of its line outside
its box, its heads, a table's borders. Every fill of a shape is painted first, then its inner shadow, then
every line. The other effects follow one after another, each of what the last one left.

An SVG filter moves an edge by a square, further at a corner than along a side. A glow's and a soft
edge's edge moves as far in every direction, so it is made of four steps: what is painted made whole, a
small square so that no thin line is lost, a blur, and a cut.

Measured on 241 drawings: `corpus/ground-truth/effects.json`, and
[ADR 0072](../../docs/adr/phase-2-geometry-and-paint/0072-an-effect-is-worked-out-of-all-that-is-painted.md).

## Using it

```ts
import { createTextEngine, layoutSlide, renderSlide } from '@pptx-studio/render-svg';

const svg = renderSlide(slide, { cx: 12192000, cy: 6858000 }, { width: 960, height: 540 });
const placed = layoutSlide(slide, createTextEngine());
```

User units are EMU, which is what `p:sldSz` says and what every number the model and `paint` hand
over is already in — a stroke width, a pattern tile's six points, a blur radius. `layoutSlide`
returns the placed tree on its own, for a caller that wants to hit-test or draw it some other way;
`@pptx-studio/render-dom` mounts the identical node tree as live elements.

`layoutSlide` takes the text engine because a table's rows are as tall as its text. With `null` they
keep the height the file gives them. `tableCellAt` finds the cell under a point of a placed table.

## What it does not do yet

- **A chart, a diagram** and any other `p:graphicFrame` but a table draw nothing: they are parsed and
  preserved.
- **A compound stroke on a shape** draws as a single rail. A table's border draws every rail.
- **A cell's bevel**, `a:cell3D`, is parsed and not drawn.
- **A shadow that is scaled or skewed** is drawn as large as its shape, and one with
  `rotWithShape="0"` turns with it. `a:reflection` and `a:fillOverlay` are not drawn.
- **The shade of a path**, `a:path/@fill`, is not drawn: the sides of a cube are as light as its front.
- **A closed outline, a fill and a picture** are laid out in their box as written, where PowerPoint puts
  the box on whole pixels first, as this does for an open line.
- **A `path="rect"` or `path="shape"` gradient** is emitted as an ellipse rather than as concentric
  rectangles. SVG has no primitive for a Chebyshev ramp, and an ellipse inscribed in the shape is
  much closer than a circle. Named as an open question rather than as a solved one.
- **Every character is drawn in its run's `a:latin` typeface**, whatever its script: `a:ea`, `a:cs`
  and `a:sym` are not read.
- **Columns after the first**, the ellipsis of `vertOverflow="ellipsis"`, and tab stops are not drawn.

## Text

Real `<text>` and `<tspan>`, never `foreignObject` — which taints a canvas and is dropped inside an
`<img>` by Safari. One `<text>` per line and one `<tspan>` per run, and no `x` on the tspans: a
line is shaped as one string and a run boundary splits only the drawing call, so a tspan carrying
its own position would lose the kern that crosses it. A `dx` or `dy` moves the pen only where a piece
does not start where the last one ended, or is raised. A glyph that stands upright in a turned line, or
in a stacked column, is a `<text>` of its own.

The text of a shape is a **sibling** of its geometry, not a child. `flipH` mirrors the outline and
leaves the glyphs alone, so text cannot sit inside the group that carries the mirror; `flipV` turns
the whole block half a revolution about the frame centre. Measured 20 of 20 in experiment T8, where
counter-flipping both axes — which is what the plan assumed — fits 10.

Every baseline is placed from the typeface's own box, at any line spacing, which is not the CSS
half-leading model every browser implements: that fits 4 of 360 probes. A line ends at `a:br`, an
empty paragraph takes the height of its mark, and the space above the first paragraph and below the
last is dropped unless `@spcFirstLastPara` keeps it. A justified or distributed line is stretched with
`letter-spacing` and `word-spacing` over the gaps PowerPoint widens, which depend on the language its
text is tagged with. `layoutText` sets a body, turns it and anchors it, and 516 bodies PowerPoint drew
are held to it, string by string.

`corpus/ground-truth/line-spacing.json`, and
[ADR 0067](../../docs/adr/phase-3-text/0067-every-baseline-follows-from-the-face.md).

Underlines, strikethroughs and highlights are drawn as geometry rather than asked for with
`text-decoration`, because Chromium's own decoration agrees with PowerPoint on none of eight faces
and CSS cannot place a strikethrough at all. Underlined neighbours share one place, and a highlight is
as deep as every face on its line. `highlightNodes` and `ruleNodes` hand over a line's own, which is
what the HTML layer paints with.

`corpus/ground-truth/text-rendering.json`, and
[ADR 0034](../../docs/adr/phase-3-text/0034-text-in-both-renderers.md).

Each run's `font-family` is whatever `TextOptions.cssFamilyFor` answers for it, and by default the
run's own family, quoted: this renderer measures and draws through one name, so the two agree by
construction. A caller that measures elsewhere passes a hook that names the face it measured in
first — `@pptx-studio/cli` does, out of font tables — so its markup says what was drawn rather than
only what was asked for.
[ADR 0052](../../docs/adr/phase-3-text/0052-the-box-rounds-half-up-and-the-markup-names-its-face.md).
