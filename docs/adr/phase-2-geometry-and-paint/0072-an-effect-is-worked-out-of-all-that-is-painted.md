# 0072 — An effect is worked out of all that is painted

Date: 2026-12-26
Status: **accepted** — 250 drawings put 14 questions to PowerPoint. One reading answers every one of
them exactly, and each of 25 rivals misses at least one drawing. An effect is worked out of
everything its shape paints, and one effect of what the one before it left. Every line of a shape
lies over every fill of it, with the inner shadow between the two. A glow and a soft edge move their
edge as far in every direction, by the recipe ECMA-376 gives for `a:alphaOutset`. The renderers had
thirteen things wrong with effects, all fixed.

**Part of sub-phase 4.4.** A table goes under effects as a shape does, and paints more than its box:
its borders lie half outside it. ADR 0023 measured how far each effect blurs one opaque box and how
two of them lie over each other, and painted nothing. What an effect is worked out of it did not
ask, and the renderers took it to be the shape's box.

Code: `packages/paint/src/effect.ts`, `packages/render-svg/src/effects/`,
`packages/render-svg/src/shape.ts`, `packages/render-svg/src/table/draw.ts`,
`tools/gate3/checks.ts`, `tools/ground-truth/paint/effects/`. Fixture:
`corpus/ground-truth/effects.json`. Changeset: `.changeset/a-shadow-is-of-all-that-is-painted.md`.

---

## C16 — the drawings

Twenty-eight drawings are put under up to two effects: a box, one with a wide pen and one with an
inset pen, a picture with a border, a table, five shapes of several paths, boxes one can see through
or that have no fill, triangles with a mitred and a bevelled corner, a callout, lines with and
without heads, a diamond, a triangle, an oval and a line of half a point. PowerPoint 16.0 build
20625 exports each at two pixels to the point, twice, and both exports have to agree.

Most questions are answered by the rectangle a drawing is seen in, and that of its red parts alone:
a shadow is red, and thrown 140 points clear. Three are answered by colours along a row. The
analysis scores every reading and throws unless the winner fits every drawing and each rival misses
one.

| question                                              | the rule                                                                          | fits  | the rivals                                                                        |
| ----------------------------------------------------- | --------------------------------------------------------------------------------- | ----- | --------------------------------------------------------------------------------- |
| what a shadow is thrown of                            | everything painted: half a pen past the box, heads, borders                       | 20/20 | the box 2                                                                         |
| what a glow is laid round                             | everything painted                                                                | 5/5   | the box 2                                                                         |
| what a blur spreads                                   | everything painted                                                                | 5/5   | the box 2                                                                         |
| what a soft edge eats into                            | everything painted                                                                | 5/5   | the box 2                                                                         |
| what a blur that does not grow is cut to              | the rectangle of everything painted                                               | 14/14 | the box 1, not cut 0                                                              |
| where an inner shadow lies                            | on the fills of all paths as one, along the side `dir` points at, under the lines | 70/70 | path by path 61, on the other side 21, over the lines 16, inside the lines too 10 |
| in which turn a shape of several paths is painted     | every fill, then every line                                                       | 5/5   | path by path 1                                                                    |
| what a soft edge does to what is inside               | nothing: only the rim fades                                                       | 4/4   | it is blurred through 0                                                           |
| what the second of two effects is worked out of       | what the first left                                                               | 26/26 | each of the drawing alone 5                                                       |
| how a glow's and a soft edge's edge moves             | cut, blurred, and kept where anything is left                                     | 24/24 | as by a disc 12, as by a square 9                                                 |
| what a glow after another effect is laid round        | all that is still painted, however faint                                          | 11/11 | the drawing as it was 7, what is left at half strength 3                          |
| how far an inner shadow's blur goes, and how it mixes | a deviation of a third of the radius, in sRGB                                     | 12/12 | half the radius 6, all of it 6, mixed in linear light 2                           |
| what an opacity does to an effect                     | a shadow is as faint as its shape; a glow and a soft edge are not                 | 10/10 | all of them whole 7, all as faint 3                                               |
| what an effect that reaches nowhere paints            | a shadow itself; a glow the shape once more, in the shape's own colours           | 9/9   | no shadow 6; a glow in its own colour 3, no glow 3                                |

A fill that is 1 % opaque glows as an opaque one does. A glow whose `rad` is nought or not written
makes a see-through shape denser: a half opaque one comes out three quarters opaque. PowerPoint
writes no such glow itself: one whose size is set to nought is gone from its file.

The colours fit to 1.25 shades of 255. The bound is 1.5, half a shade for each of the three
roundings between a colour and its pixel.

## The turn effects are painted in

A file cannot say an order: `a:effectLst` is a sequence. PowerPoint's is

1. every fill of every `a:path`;
2. the inner shadow, of all of those fills together;
3. every line, each path's by itself;
4. soft edges, of all of that;
5. the blur, of what is left;
6. the glow, beneath, of what is left;
7. the outer or preset shadow, beneath, of all of that with its glow.

**A shape with no fill has no inner shadow**, and neither has a line. Through a see-through line the
shadow under it is seen. On a see-through fill it is seen all over: it is as strong as the shadow's
own opacity times the fill's, times what the moved fill leaves uncovered.

**A table is one picture to an effect.** Its inner shadow lies over its borders, where a shape's
lies under its lines.

**A soft edge is a mask.** What a shape shows is multiplied by its own coverage, drawn in and
blurred. So a photograph stays as sharp as it was up to the rim.

## How an edge is moved

ECMA-376 §20.1.8.3 says of `a:alphaOutset`: "This is equivalent to an alpha ceiling, followed by
alpha blur, followed by either an alpha ceiling (positive radius) or alpha floor (negative radius)."
That is what a glow and a soft edge do as well, to the pixel:

1. every pixel with anything on it is whole;
2. it is blurred by a Gaussian of a third of the radius, cut off at the radius, in two passes that
   each round to a whole shade of 255;
3. a glow keeps every pixel with anything left on it, and a soft edge only those that are still
   whole;
4. the result is blurred again, by the same Gaussian.

A glow's radius here is half the one it declares (ADR 0023, rule 7).

**That is where the nine tenths come from.** On an upright side half a shade is left at 0.906 of the
radius, and on one at 45° at 0.962. The corner of a box comes out rounder than a disc rolled round
it would leave it: at the diagonal it is 0.886 as far out. A square, which is what SVG's
`feMorphology` moves an edge by, goes 1.41 as far there, and it was what we drew. This answers ADR
0023's first two open questions.

**A line thinner than a pixel is a pixel to a glow**, which is the "ceiling". So the glow of a
hairline is as wide as that of a box.

**What an effect before it has faded is painted still.** After a soft edge a glow begins where the
last shade of the shape is, which is where the shape began: a box has the glow it has without the
soft edge. After a blur it begins 0.906 of the blur's radius further out, and after one that does
not grow, at the rectangle it is cut to.

## What the renderer draws

- **The room a filter is worked out in holds everything its steps paint**, walked from the rectangle
  of what is drawn under it. Nothing is added to it, and nothing is cut off by it.
- **An edge is moved by four steps of one chain**: whatever is painted made whole, a square of a
  fifth of the way so that no thin line is lost, a blur, and a cut at a twentieth of full strength,
  or at nineteen twentieths for a soft edge.
- **A cut at a twentieth and not at the last shade.** Chromium blurs with three boxes on a processor
  and with a Gaussian on a graphics card, and the two leave their last shade at 0.72 to 0.83 and at
  0.81 to 0.84 of the radius. At a twentieth both are where the Gaussian is.
- **One chain and not three crossed squares**, which were as good a disc. A browser works out a step
  again for each step that reads it, and a slide of those took 15 to 37 seconds.
- **A blur that does not grow is cut by a flooded window.** Cut by its own rectangle it would hand
  that on: in SVG a step's default rectangle is that of the steps it reads, so a glow after it was
  drawn inside.
- **Where a path is filled last and lined first, and has no inner shadow between, it is one node.**
  Elsewhere its fill and its line are two.

It is off PowerPoint's by at most half a point on every upright drawing of C16, and by at most a
point and a half where a slanted or curved edge is moved or a glow follows another effect. The rest
is Chromium's three boxes, which are a sixteenth narrower than the Gaussian they stand for.

**What it costs.** A slide whose shapes have one effect each takes 0.3 s to paint on a processor,
and the two decks of extreme effects 0.9 to 2.8 s; before, 0.5 and 0.8 to 1.0. On a graphics card
all of them take 0.1 to 0.7 s.

**Gate 3.** A line is a pixel wide at least, so at a small zoom it is wider among its shape, and so
is the room of a filter over it. The gate leaves out the numbers of a filter's room, and of the
window a blur is cut to. It compares every step, and that the window is there. All 250 drawings are
one drawing at every zoom by that rule. Without it 195 of the 964 comparisons of the first 241 fail.

## What the renderers had wrong

1. A filter's room was the shape's box and a margin: half of a wide line, an arrow's head and a
   table's borders were cut off.
2. An inner shadow lay on the side `dir` points away from.
3. … over the lines,
4. … and at a see-through fill was mixed as if it were opaque.
5. A shape with no fill had one.
6. A line of one path lay under the fill of the next, in part or whole: in `chartPlus`, `chartStar`,
   `chartX`, `cloudCallout`, `cornerTabs`, `plaqueTabs` and `squareTabs`.
7. A soft edge took the least of each colour channel in a square about every pixel and blurred that,
   so a photograph lost its picture.
8. Glows and soft edges moved an edge by a square: 1.41 as far at a corner.
9. Every effect was worked out of the shape alone and not of what the others left.
10. A blur with `grow="0"` grew.
11. A glow behind a see-through shape was as faint as the shape.
12. Colours were mixed in linear light.
13. Soft edges and blurs were done in the order the file lists them.

## What moved in the public API

In `@pptx-studio/paint` a `FilterGraph` is the list of its steps, and the last one makes the
picture. `effectFilter` takes the rectangle of what is painted beside the shape's box.
`innerShadowFilter` is new, since that shadow goes under the lines, and so is `filterRegion`, which
walks a graph for the room it needs. The step `spread` moves an edge, in place of `morphology`.
`effectMargin` and `shadowBox` are gone: they guessed the room from the box. A step that reads what
no step before it makes throws `EFFECT_INPUT`. `@pptx-studio/render-svg` does not export
`withEffects` any more.

## Open questions

1. **What a blur that does not grow is cut to.** PowerPoint cuts six of the twenty drawings to more
   than is painted there: the inset pen, the table and four of the open lines. No reading tried fits
   all six. PowerPoint has no button for `a:blur`, so a file rarely has one.
2. **PowerPoint blurs widely on a coarser grid.** In a scratch deck of twelve radii over a box, a
   diamond and a triangle, the recipe is exact to a radius of 24 pixels. From 28 on up a side is
   half a point to a point off it, and a sharp corner up to one and a half.
3. **A glow after a very wide soft edge falls short on a curve.** Chromium's three boxes leave less
   at the end of their reach than the Gaussian does. An oval 280 points wide under a soft edge of 50
   and a glow of 40 comes to 152 points where PowerPoint's comes to 157.
4. **A scaled or skewed shadow is drawn unscaled.** SVG has no filter step that scales. PowerPoint's
   own "Offset: Center" has `sx="102000" sy="102000"`, so it shows no rim in ours.
5. **`rotWithShape="0"` is not read.** Such a shadow falls the same way whichever way its shape is
   turned, and the third effect style of the Office theme has it.
6. **`a:fillOverlay` and `a:reflection` are not drawn.** ADR 0023 has a reflection's numbers.
7. **The shade of a path is not drawn.** `a:path/@fill` darkens or lightens one path of a shape. In
   a scratch deck PowerPoint mixes a solid fill with black by 40 % for `darken` and 20 % for
   `darkenLess`, and with white by as much for `lighten` and `lightenLess`, in sRGB. Thirty-four
   paths of the presets have one: a cube's top and side, a can's lid, the eyes of a smiley.

`docs/plan/phases.json` carries 4 to 7.

## Verification

- **Tests from the fixture.** `packages/render-svg/src/effects/replay.test.ts` paints all 250
  drawings again in Chromium from their markup and compares the rectangle each is seen in, or its
  colours: within half a point, and within a point and a half for the questions of a moved edge. The
  tally of rules and rivals is held by a test. `packages/paint/src/lines/line.test.ts` holds the
  steps of each graph, and `tools/gate3/gate3.test.ts` that all 250 are one drawing at every zoom.
- **PowerPoint's own pixels.** Fifteen of the 254 slides `pnpm fidelity` compares have an effect,
  and none is further from PowerPoint than before: `b09-picture-01` goes from 9,780 to 9,842 of
  10,000. In Gate 3 thirteen slides have one. At 100 % seven of them are closer and none is further,
  and over the three other zooms of the stage 32 pictures are closer and four further by one. On
  thumbnails 120 pixels wide six are closer and five further, by 1 to 7 of 10,000.
- **Baselines** are recorded again with the count of 15 and 65 pictures stated to `--record`, on
  Windows here and on Linux by the `baselines` run 51939343128.
- **Mutants.** 337 small changes of the code of effects, one at a time: 316 are caught. The other 21
  change nothing that shows: ten are defaults nothing reads, six move an exact limit, four say the
  same another way and one saves work.
