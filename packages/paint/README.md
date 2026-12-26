# `@pptx-studio/paint`

DrawingML colour, fills, strokes and effects: the **six colour bases**, the **twenty-eight
transforms** applied in document order, and resolution against a **theme** and a **colour map**
(2.6); **gradients** and the **54 preset pattern tiles** (2.7); the **eleven dash arrays**, the
**five compound strokes**, and the **blur that four different attributes all turn out to be** (2.8);
and the **five arrowheads**, with what each takes of its line (4.4).

Every rule in this package was measured against Microsoft PowerPoint rather than derived from the
standard, because on the question that matters most the standard says nothing at all: ECMA-376
defines `a:tint` as "10% of the input colour combined with 90% white" and never says which colour
space the combining happens in. The credible implementations disagree by up to **73 units out of
255** — on every themed fill in every deck.

```ts
import { resolveColor, toCss } from '@pptx-studio/paint';

// <a:schemeClr val="accent1"><a:lumMod val="60000"/><a:lumOff val="40000"/></a:schemeClr>
const color = {
  space: 'scheme',
  name: 'accent1',
  transforms: [
    { op: 'lumMod', val: 60000 },
    { op: 'lumOff', val: 40000 },
  ],
} as const;

toCss(resolveColor(color, { scheme, map })); // '#8FAADC'
```

That is PowerPoint's own "Accent 1, Lighter 40%" swatch, and `8FAADC` is the number it paints.

## The three spaces

A renderer that does all of this in one colour space is wrong on more than half of the operators.

| space         | transfer                 | operators                                          |
| ------------- | ------------------------ | -------------------------------------------------- |
| linear sRGB   | the sRGB piecewise curve | `tint` `shade` `inv` `red*` `green*` `blue*`       |
| sRGB          | none                     | `gamma` `invGamma` `gray`                          |
| HSL over sRGB | none                     | `hue*` `sat*` `lum*` `comp`                        |
| —             | —                        | `alpha` `alphaMod` `alphaOff` are a fourth channel |

Scoreboard for the first row, worst error against PowerPoint over the 102 `tint` and `shade`
swatches of sub-phase 0.7-C:

| model                                   | worst  | exact   |
| --------------------------------------- | ------ | ------- |
| sRGB piecewise linearisation            | 0/255  | 102/102 |
| power law γ=2.3 (LibreOffice)           | 8/255  | 41/102  |
| Apache POI's asymmetric pair            | 73/255 | 51/102  |
| arithmetic straight on the 0–255 values | 73/255 | 0/102   |

Apache POI is the interesting loser: it linearises `shade` and computes `tint` straight on the sRGB
values, so it is exactly right on half the question.

The middle row of the first table is the strongest evidence in the set. **`a:gamma` _is_ the sRGB
de-linearisation** and `a:invGamma` is its exact inverse — the file format exposes the curve
directly, which independently confirms the curve the top row uses.

## Things that are easy to get wrong, and are pinned by measurement

- **Transforms apply in document order, and order changes the colour.** On `#4472C4`, `lumMod 60%`
  then `lumOff 40%` is `8FAADC`; the reverse is `517CC8`. `tint 50%` then `shade 50%` is `8D93A7`;
  the reverse is `BEC2D1`. A renderer that sorts transforms into a canonical order gets one of every
  such pair badly wrong, and the first pair is PowerPoint's own gallery.

- **Every transform hands the next one a _clamped_ colour.** `lumOff 60%` then `lumOff -60%` is
  `666666`, not the colour you started with: the first drives lightness to 1.12, which paints white,
  and taking 0.6 back off white is mid-grey. Carrying the un-clamped state across the boundary is
  94/255 wrong. An intervening `gamma`/`invGamma` round trip changes nothing, and neither does an
  intervening `alpha`.

- **But the arithmetic _inside_ one transform is not clamped.** `satMod 200%` and `satMod 300%` on
  `#4472C4` are different colours — `0460FF` and `004EFF`. Pinning saturation at 1 gives one answer
  for both.

- **`a:scrgbClr` is linear light, not sRGB percentages.** `r="50000"` is `BC`, not `80`. This is the
  single largest divergence in colour and the name is the only clue: scRGB is a linear-light space.

- **`a:inv` is a complement in _linear_ light** — `#4472C4` inverts to `F8EBB3`, not to the channel
  complement `BB8D3B`. **`a:comp` is something else entirely**: half a turn of hue with saturation
  and lightness untouched.

- **`a:gray` is the Rec.709 luma of the _sRGB_ values**, with no linearisation. `#FF0000` becomes
  `363636`, not `7F7F7F`.

- **`dk1`/`lt1`/`dk2`/`lt2` bypass the `clrMap`; `bg1`/`tx1`/`bg2`/`tx2` and the accents go through
  it.** Every deck ships an identity-ish map, under which both readings agree — which is exactly why
  this bug survives to production. Measured against a master whose map was crossed on purpose.

- **`ST_Percentage` has two spellings and both are accepted.** `val="60000"` and `val="60%"` mean
  the same thing inside the same Transitional part, and `val="60.5%"` works too. `parseInt("150%")`
  is `150`, so a 150% transform silently becomes 0.15%.

- **`a:prstClr`'s 147 names are not CSS colour names.** Not one of them: DrawingML abbreviates
  (`dkBlue`, `ltGray`, `medOrchid`) where CSS spells the words out, so `color: dkBlue` is not the
  wrong colour, it is no colour at all.

## `a:sysClr`, where we differ from PowerPoint on purpose

The plan said `a:sysClr` "prefers `@lastClr`". It does not — 2.6 wrote
`<a:sysClr val="windowText" lastClr="FF00FF"/>` and PowerPoint painted it black, from the machine's
palette, ignoring the attribute. `@lastClr` is what its name says: a cache of what the writer's
machine resolved, for a reader that has no machine to ask.

This package is that reader. A browser has no Windows system palette, and the viewer's theme is not
the author's, so `resolveColor` takes `@lastClr` first and falls back to a table of one Windows 11
light theme. That reproduces what the deck looked like where it was written, which is the closer
answer to what its author meant.

## Gradients

`a:gradFill` is two questions — what curve joins the stops, and where the ramp runs — and
PowerPoint answers both in ways the standard does not mention.

**Some gradients are not linear.** One with **two distinct colours and a stop at each end** goes
through a curve: black to white paints `BABABA` at its midpoint, not `808080`. Anything else is
linear in sRGB.

Note _colours_, not _stops_. `[0 white][50% black][100% white]` has three stops, two colours, and is
curved; `[0 black][50% 808080][100% white]` has the same three positions, three colours, and is
linear. That distinction is not academic — variants 3 and 4 of every gradient in PowerPoint's own
gallery are three stops in two colours, so "two stops" would be the wrong rule for a great many real
decks. The two conditions together are exactly the gradient GDI+ can express as a two-colour brush
with a blend array, which is the only one of its two constructors that gamma-corrects.

The curve blends in a plain **2.2 power** — not the sRGB piecewise transfer, not linear light — and
it ships as a table rather than a formula, because no closed form fits better than eight of 255. The
plan predicted `1 - (1 - t)^1.875`; that is the closest one-parameter fit through the middle of the
range and it misses the dark end by thirteen.

`resolveGradientStops` therefore returns **fifteen** stops where the file had two. SVG interpolates
stop colours linearly in sRGB and `color-interpolation` is not implemented for gradients anywhere,
so pre-sampling is the only way to draw the curve at all. Fifteen adaptive knots hold PowerPoint's
own export to 1.9 of 255 in both directions.

**Where the ramp runs.** `@ang` is clockwise from +x with y down. `@scaled="1"` bends the angle
_towards_ the long axis — `atan2(w·sin a, h·cos a)` — because what the unit square stretches is the
bands, not the arrow; on a 3:1 shape a written 45° renders at 71.6° and the inverted reading predicts
18.4°. The ramp spans the shape's full projection onto that direction, so the extreme corner is
exactly the first stop.

Use `linearGradientVector` and emit `gradientUnits="userSpaceOnUse"`. `objectBoundingBox` is wrong
for **both** values of `@scaled`: it reproduces the bend but shears the ramp, putting the corner of a
3:1 shape at 0.21 where PowerPoint puts it at 0.01.

**Path gradients.** Stop 0 sits at the focus and the last at the edge — the same way round as SVG, so
nothing is reversed. `a:fillToRect` behaves as a point at its centre; its extent is not a flat
region. `path="circle"` is a true circle reaching its last stop at the corner, not an ellipse fitted
to the box. `path="rect"` is Chebyshev normalised per axis to the edge the ray faces.

## Patterns

The 54 `ST_PresetPatternVal` tiles are **measured**, not transcribed. PowerPoint was asked to author
one shape per `MsoPatternType`; it accepted exactly 54 and spelled each name itself, and the pixels
were read from a 96 DPI export.

The tile is eight pixels at 96 DPI — 6 pt, 76200 EMU — and that is a fixed **physical** size. Export
the same shape at 640, 1280, 1920 and 2560 pixels wide and the period is 4, 8, 12, 16. So
`patternUnits="userSpaceOnUse"` with a size in slide units; `objectBoundingBox` would make a wide
shape's hatching coarser than a narrow one's.

Tiles are stored as coverage rather than bits, because three of them — `dnDiag`, `upDiag`,
`diagCross` — are drawn as antialiased lines. `lgGrid` and `cross` measure byte-identical, which is
the only such pair and matches GDI+ aliasing `LargeGrid` to `Cross`. The `pctNN` names are labels:
`pct75` covers 88% of its tile and `pct20` covers 13%.

**A tile starts at the slide's corner, whatever it fills.** A shape, a cell, a group and a line all
show one grid of tiles that lies over the slide, and it does not turn or flip with them. Measured on
14 tables and shapes in C12, and [ADR 0070](../../docs/adr/phase-4-tables-and-smartart/0070-a-tables-borders-are-strokes-of-its-grid.md).

A missing `a:fgClr` paints black and a missing `a:bgClr` paints white, whatever the theme.

## Strokes

`a:ln` is where the standard and Office part company most often. Four of the numbers below
contradict either ECMA-376 or the obvious reading of it.

### The eleven dash arrays, in multiples of the stroke width

| preset    | array | preset          | array       |
| --------- | ----- | --------------- | ----------- |
| `solid`   | —     | `dashDot`       | 4 3 1 3     |
| `dot`     | 1 3   | `sysDashDot`    | 3 1 1 1     |
| `sysDot`  | 1 1   | `lgDashDot`     | 8 3 1 3     |
| `dash`    | 4 3   | `lgDashDotDot`  | 8 3 1 3 1 3 |
| `sysDash` | 3 1   | `sysDashDotDot` | 3 1 1 1 1 1 |
| `lgDash`  | 8 3   |                 |             |

For once the widely quoted arrays are exactly right, and they are right three ways over: measured
from the pixels, cross-checked against an explicit `a:custDash` of each quoted array painting
an identical row, and shown to scale with `@w` at 3, 6 and 24 points.

### The cap, which is both a default and a trap

`a:ln/@cap` **defaults to `flat`**, not to the `sq` ECMA-376 specifies — a 200pt
line at 24pt wide spans 300..500 with no `@cap` and 288..512 with `cap="sq"`. This is not
an obscure corner: PowerPoint's authoring UI writes `@cap` for exactly two of its twelve dash
styles and for nothing else, so this default is the state of almost every line in almost every deck.

And a cap **does not lengthen a dash**. `dot` is `[1, 3]`, and with `cap="rnd"` it
still paints ink of exactly one width and a gap of exactly three. SVG's `stroke-dasharray` does
not work that way — it describes the path the cap is then added to — so for a round cap
`dashArray()` shortens each dash by one width and lengthens each gap by one:

```ts
dashArray(PRESET_DASHES.dot, w, 'flat'); // [w, 3w]
dashArray(PRESET_DASHES.dot, w, 'rnd'); //  [0.001w, 4w]  - a disc, and the same period
```

Copy the array across unchanged with `stroke-linecap: round` and every dot is twice as long as
it should be.

A square cap is not a cap of the dashes at all: it lengthens the line at its two ends by half a width
and leaves every dash between them flat. So `svgStroke` answers `butt` for a dashed line with
one, and lengthening the line is the renderer's.

### Joins, and two more defaults SVG disagrees with

The join **defaults to `round`** where SVG defaults to `miter`, and the miter limit is
**8** where SVG's is **4** — bracketed between a corner of miter ratio 7.91 that paints a full spike
and one of 8.01 that falls back to a bevel. `@lim` is a percentage of the _whole_ stroke width,
not of half of it. `svgStroke` therefore always writes `stroke-linejoin` and
`stroke-miterlimit` out; omitting either would be wrong twice over.

An `a:ln` with no `@w` is **0.75pt**. An unstyled shape has no `a:ln` at all and
takes its stroke from `p:style/a:lnRef` into the theme, which is 2.9's problem rather than this
package's.

### `@cmpd` subdivides the width; it does not add to it

| `@cmpd`     | rails and gaps, outside first |
| ----------- | ----------------------------- |
| `sng`       | 1                             |
| `dbl`       | ⅓ · ⅓ · ⅓                     |
| `thickThin` | 0.6 · 0.2 · 0.2               |
| `thinThick` | 0.2 · 0.2 · 0.6               |
| `tri`       | ⅙ · ⅙ · ⅓ · ⅙ · ⅙             |

A `dbl` at 36pt is two 12pt rails with a 12pt gap, spanning 36pt in total — not two 36pt rails,
and not a 72pt band. The table is stored as whole sixtieths and `compoundRails` divides last,
so a third of a 36000 EMU stroke is 12000 and not 11999.988.

### The five heads, and what each takes of its line

`lineHead` gives a head as the figure PowerPoint paints, how far short of its end the line under it
stops, and the `reach` it points away from. Every number is in pens: the line's own as drawn, or two
points where the line is written no wider (`headPens`). On a line one pixel wide, where a pixel is
less than `MIN_FILLED_PEN`, a filled head is larger by as much, and the line stops where it did.

| head             | along it, `sm`/`med`/`lg`                                        | across it                   | where its line stops        |
| ---------------- | ---------------------------------------------------------------- | --------------------------- | --------------------------- |
| triangle         | 2 / 3 / 5                                                        | 2 / 3 / 5                   | half a pen inside its back  |
| stealth          | 2 / 3 / 5, notched 1 / 1 / 2 deep                                | 2 / 3 / 5                   | at its notch                |
| diamond and oval | 2 / 3 / 5, centred on the end                                    | 2 / 3 / 5                   | at the end, inside the head |
| open `arrow`     | arms 2 / 3 / 4.5 long, from a corner as far back as its mitre is | 1.25 / 1.75 / 2.5 each side | at that corner              |

- **A diamond and an oval are centred on the line's end.** The other three put their tip there.
- **An open `arrow` is a stroked V**, drawn with the line's own pen, round at its two ends and mitred
  at its corner.
- **A head points away from where the line leaves a circle of its `reach` about its end**, not along
  the line's last tangent. The two differ wherever a line bends.

Read off an EMF export of 212 lines, corner for corner: `corpus/ground-truth/line-ends/figures.json`,
and [ADR 0071](../../docs/adr/phase-2-geometry-and-paint/0071-a-line-stops-inside-its-head.md).

## Effects

Four attributes on four elements — `a:outerShdw/@blurRad`, `a:blur/@rad`,
`a:glow/@rad` and `a:softEdge/@rad` — turn out to be one operator with one constant:

> **σ = r / 3**, over fourteen measurements, with the measured ratio never leaving 0.3300…0.3338.

The edge moves for two of the four: a glow grows the shape and a soft edge shrinks it, both by
**0.9 r** and as far in every direction, while a shadow and a plain blur leave it alone. And a glow's
`r` is **half** the radius it declares — with that halving, a glow's numbers are the same two constants
as everything else's, and without it they look like two more to remember.

Neither "Gaussian" nor "isotropic" is assumed. An error function fitted to the measured edge left a
worst residual of 0.84/255 across every radius, and the ramp across a horizontal edge matched the one
across a vertical edge to **0/255** over 75 samples.

**Every effect is worked out of all that is painted, and of what the effect before it left**: not of
the shape's box, and not of the shape as it was. PowerPoint paints every fill of a shape, then its inner
shadow, then every line, and then takes the rest in this turn: soft edges, the blur, the glow beneath and
the outer shadow beneath that. `a:effectLst` is an `xsd:sequence`, so a file cannot say an order and a
renderer has to know one. 241 drawings say so: `corpus/ground-truth/effects.json`, and
[ADR 0072](../../docs/adr/phase-2-geometry-and-paint/0072-an-effect-is-worked-out-of-all-that-is-painted.md).

Three more things a renderer has to get right:

- **`dir` is zero along +x and turns toward +y** — clockwise on screen. Measured at all eight
  multiples of 45° and agreeing with `Shape.Shadow.OffsetX`/`OffsetY`.
- **`@algn` names the point that stays put** under a shadow's scale and skew, and defaults to
  `b`, bottom-centre. `sy="-100000"` therefore mirrors about the bottom edge.
- **An inner shadow darkens the edge `dir` points at**, which is the opposite of what the naive
  offset-and-invert derivation predicts. Probed in both directions, because one reading is not a
  rule.

`effectFilter` returns a typed list of steps rather than markup, because the package has no DOM: the last
one makes the picture. It takes the shape's box, which a shadow is scaled about, and the rectangle of
what is painted, which a blur with `grow="0"` is cut to. `innerShadowFilter` is apart from it, since that
shadow goes under the shape's lines. `filterRegion` walks a list for the room it paints in. The step
`spread` moves an edge and says no more than how far, and by how much the edge is blurred already: SVG
has no filter that does it, and `render-svg` makes it of four.

**`a:prstShdw` is real and undocumented.** Twenty of PowerPoint's forty-three legacy shadow
presets save as this element, which the plan for this sub-phase does not mention and no renderer this
project has read implements. What each of the twenty paints is recorded in the fixture; they are not
all plain offset shadows — some are squashed to half height, some stretched to three times the
width, some skewed.

## What is not here

- Nothing is painted: that is `render-svg`'s and `render-dom`'s.
- `a:prstShdw` is recorded, not modelled — twenty measured boxes, no transforms behind them.
- `a:reflection` is a type and a measurement, not a renderer. `a:fillOverlay` is not read.
- A shadow's scale and skew are in its step, a `matrix`. SVG has no filter for one, so `render-svg`
  draws the shadow unscaled, where its corner lands.
- An inset pen, `algn="in"`, is the right half of a pen twice as wide (C13, ADR 0071). `render-svg`
  builds that band.
- `a:grpFill` has a place in the `Fill` union and nothing behind it. A `grpFill` child shows the
  _slice_ of the enclosing group's fill that falls under it, which needs the group's rectangle:
  `render-svg` follows it.
- `path="shape"` falls back to the bounding rectangle. Following a real outline needs
  `@pptx-studio/geometry`, which is deliberately not a dependency of this package.
- The `clrMapOvr` chain and `phClr`'s value: this package takes a `ClrMap` and a `phClr` and does
  not know how to find them. That is the resolver in 2.9.
- Chart and diagram colour styles (`colors1.xml`, `cs:variation`) — Phase 9.
- Anything that composites. `Rgba.a` is opacity; what to do with it is the renderer's decision.

## Ground truth

`corpus/ground-truth/color-transforms.json` — 214 swatches, sub-phase 0.7-C, the transforms.
`corpus/ground-truth/color-bases.json` — 259 swatches, sub-phase 2.6, the bases, alpha, the colour
map and the percentage grammar.
`corpus/ground-truth/fills.json` — 144 probes in 23 packages, sub-phase 2.7, gradients and patterns.
`corpus/ground-truth/lines.json` — 213 probes in 47 packages, sub-phase 2.8, strokes and effects.
`corpus/ground-truth/line-ends/` — 569 lines, sub-phase 4.4, heads, caps, dashes and inset pens.
`corpus/ground-truth/effects.json` — 241 drawings, sub-phase 4.4, what each effect is worked out of.

The colour fixtures were read back two independent ways — PowerPoint's object model and the centre
pixel of its own bitmap export — and the two agree on all 464 opaque swatches. `color.test.ts` runs
every one of them through `resolveColor`; it is exact on 454 of the 455 it predicts, and off by one
unit in one channel on the last, which lands on an exact rounding tie.

A gradient has no single colour, so for C3 the bitmap is the oracle and the object model only
corroborates. `fill.test.ts` predicts every ramp in that fixture to within two bytes, with two named
exceptions where PowerPoint's rasteriser softens a corner in the ramp profile.

A stroke's answer is usually a _position_ rather than a curve, and a position is recovered far more
precisely than a pixel: an antialiased edge crosses half coverage somewhere inside one pixel, and
interpolating between the two straddling samples locates it to about a tenth of one. So the C4
fixture stores sub-pixel crossings, in points, and keeps the raw profile only where the answer really
is a shape. That is why all 34 numbers in the dash table came out within 0.02 of a whole number.
`line.test.ts` re-derives all three shipped tables from those crossings, so a measured constant
cannot quietly become somebody's memory of one.

See `docs/adr/phase-0-foundation/0007-ground-truth.md`, `docs/adr/phase-2-geometry-and-paint/0021-colour.md`,
`docs/adr/phase-2-geometry-and-paint/0022-fills.md`, `docs/adr/phase-2-geometry-and-paint/0023-lines.md`,
`docs/adr/phase-2-geometry-and-paint/0071-a-line-stops-inside-its-head.md` and
`docs/adr/phase-2-geometry-and-paint/0072-an-effect-is-worked-out-of-all-that-is-painted.md`.
