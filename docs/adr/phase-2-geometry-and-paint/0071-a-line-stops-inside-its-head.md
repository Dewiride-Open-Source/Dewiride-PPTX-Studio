# 0071 — A line stops inside its head

Date: 2026-12-26
Status: **accepted** — 569 lines put 29 questions to PowerPoint, and 392 pictures seven more about a
picture's border. One reading answers every one of them exactly, and each of 96 rivals misses at
least one. A line is cut inside its arrowhead, which points away from where the line leaves its
reach. Dashes are counted from the cut, and a square cap lengthens a line and not its dashes. A line
is drawn in its shape's box on whole pixels, and one a pixel wide is what a square on its corner
sweeps. An inset pen is the right half of a pen twice as wide, along the chords of its line. A
picture's border is a pen round what the picture and its lines cover. The renderers had twenty-six
things wrong with lines, all fixed.

**Part of sub-phase 4.4.** A table's borders are lines: they take heads, dashes, caps, rails and an
inset pen, and a cell's diagonals are drawn as a shape's line is (ADR 0070). ADR 0023 measured how
large the heads are and painted nothing, and ADR 0054 drew them as SVG markers and left what it had
not measured as its tenth open question. This measures it, for a shape's line first.

Code: `packages/paint/src/lines/{ends,line}.ts`, `packages/render-svg/src/line-ends/`,
`packages/render-svg/src/picture/`, `packages/render-svg/src/{shape,paint,transform}.ts`,
`tools/gate3/checks.ts`, `tools/ground-truth/paint/line-ends/`,
`tools/ground-truth/paint/picture-borders/`, `tools/ground-truth/lib/raster.ts`. Fixtures:
`corpus/ground-truth/line-ends/figures.json`, `pixels.json`, `thin.json`, `inset.json` and
`curved.json`, and `corpus/ground-truth/picture-borders.json`. Changeset:
`.changeset/a-line-stops-inside-its-head.md`.

---

## C13 — the probes

| fixture | lines | questions | what is read                                                                      |
| ------- | ----- | --------- | --------------------------------------------------------------------------------- |
| figures | 212   | 17        | every figure painted of a line, corner for corner and in order, from an EMF       |
| pixels  | 165   | 5         | every pixel of a line, from a PNG of a pixel to the point                         |
| thin    | 45    | 1         | the same of lines a pixel wide or less: slanted, bent, curved, closed, turned     |
| inset   | 101   | 4         | the same of lines and outlines with an inset pen, turned, mirrored, wide and thin |
| curved  | 46    | 2         | the same of curves and ovals with an inset pen, headed, dashed and turned         |

**Instruments.** An EMF export holds a line under a head as the polygon it was cut to, and the head
as the polygon, ellipse or path it is, so a rule is read off corners to 0.13 pt. A picture shows
what an EMF does not: what is put on pixels, and what shows through. `lib/raster.ts` predicts a
picture from the way C12 found the export to weigh a pixel (ADR 0070), and a line fits only when no
pixel of it is more than one grey off. Every deck is exported twice and both have to agree.
PowerPoint 16.0 build 20625.

Each question is scored with every other rule at its winner. The analysis throws unless the winner
fits every probe and each rival misses one.

## The five heads

Every number is in pens. The pen is the line's as drawn, or two points where the line is written no
wider, which is F2's rule (ADR 0054). On a line one pixel wide a filled head is never drawn as if a
pixel were under 3355.4432 EMU, which it is from 3,634 pixels to the slide's width: the head is
larger by as much, and its line stops where it did. C12 found that, and ADR 0070 has the
measurement.

| head             | along it, `sm`/`med`/`lg`                                        | across it                   | where its line stops        |
| ---------------- | ---------------------------------------------------------------- | --------------------------- | --------------------------- |
| triangle         | 2 / 3 / 5                                                        | 2 / 3 / 5                   | half a pen inside its back  |
| stealth          | 2 / 3 / 5, notched 1 / 1 / 2 deep                                | 2 / 3 / 5                   | at its notch                |
| diamond and oval | 2 / 3 / 5, centred on the end                                    | 2 / 3 / 5                   | at the end, inside the head |
| open arrow       | arms 2 / 3 / 4.5 long, from a corner as far back as its mitre is | 1.25 / 1.75 / 2.5 each side | at that corner              |

An open arrow is a stroke of the line's own pen and not of the head's, round at its two ends and
mitred at its corner. The corner lies so far back that the mitre's point is on the line's end, in
whole hundredths of a pen. On a shape's line of `w="0"` PowerPoint's picture has it as large as on
one of two points, and its EMF has none. We draw it.

| question                            | the rule                                         | fits  | the rivals                                 |
| ----------------------------------- | ------------------------------------------------ | ----- | ------------------------------------------ |
| what sizes a head has               | an open arrow its own, a stealth's notch its own | 45/45 | one table for all 38, a quarter's notch 36 |
| where the line stops                | inside, as above                                 | 12/12 | 2.5 pens short 4, never 0, at the back 0   |
| what a head is sized from           | two points or more; a V is drawn with the line's | 12/12 | both with two points 9, both the line's 6  |
| how an open arrow's corner is drawn | as a mitre                                       | 3/3   | as the line's join says 1                  |
| … and how far back it is            | in whole hundredths of a pen                     | 11/11 | exactly 4                                  |

ADR 0023 has a stealth's notch as a quarter of its length and one table for every head. Both came
from a silhouette, which shows neither the notch nor where a V's arms end.

## Which way a head points, and what it takes

**A head points away from where the line leaves a circle about its end.** The circle's radius is the
head's own reach: a triangle's length, a stealth's notch, half a diamond or an oval, an open arrow's
corner. On a straight line every reading agrees. On a bend none of the obvious ones does.

| the way of a head on a bend, 15 lines    | fits  |
| ---------------------------------------- | ----- |
| **from where the line leaves its reach** | 15/15 |
| from where the line is cut               | 6/15  |
| from the head's far edge                 | 3/15  |
| along the line's last tangent, as SVG    | 1/15  |

**From the cut the line goes straight** to where a curve comes out of the head, or to its next
corner.

**The first head is fitted to the line and the second to what is left**, 5/5; each on its own fits 3
and the tail first 4. That is visible where a connector's end is shorter than its head.

**Where the heads take all of a line only they are drawn**, 6/6, against a stub as far as the
cut, 5. The head still points along the line, and a line that ends where it starts has none.

**Which path takes a head** (9/9). Of a shape's `a:path`s that have a stroke and nothing closed in
them, the first takes `a:headEnd` on every run it has and the last `a:tailEnd`. Counting paths
without a stroke fits 7, a head on every open run 5, and only the outermost runs 4.

## Caps and dashes

| question                                | the rule                                                                      | fits  | the rivals                                                                            |
| --------------------------------------- | ----------------------------------------------------------------------------- | ----- | ------------------------------------------------------------------------------------- |
| a cap under a head                      | a square one is dropped and a round one stays                                 | 7/7   | both dropped 6, both kept 3                                                           |
| where dashes are counted from           | the cut                                                                       | 4/4   | the line's written start 1                                                            |
| what a square cap does to a dashed line | lengthens its two ends, the last from a dash with half a pen after it or less | 10/10 | only from a dash on the end 8, nothing 1, every dash 0, every dash shortened for it 0 |
| where round-capped dashes begin         | the first dash's own line begins with the line; a pen into a closed outline   | 7/7   | with the line always 3, the cap's edge on it 0                                        |
| where a closed outline's dashes begin   | with its last edge, leaving out one that has come back to the start           | 6/6   | with the edge that closes it 5, at its first point 2                                  |

A round cap is inside its dash, as ADR 0023 found: the dash is a pen shorter and its two half discs
make it up. A square cap is not a cap of the dashes at all.

**Every dash and every gap is a thousandth of the pen long at least**, whatever the cap (10/10). As
long as written fits 1, a thousandth longer 2, only under a round cap 1, and a line with nothing for
either as a solid one 1.

A dash that ends exactly on a corner is on one side of it or the other by the last digit of a sum,
so no probe asks it.

## Which pixels a line takes

| question                                  | the rule                                                                                        | fits  | the rivals                                                                                                                                                                                |
| ----------------------------------------- | ----------------------------------------------------------------------------------------------- | ----- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| what is put on whole pixels               | the shape's box, and its geometry is drawn in that, an odd pen half a pixel on                  | 96/96 | paths of no stated size stretched with it too 84, all of it moved and nothing stretched 68, each corner 62, all but the heads 41, without the half pixel 32, nothing 4, with hard edges 0 |
| what a pen under a pixel and a half draws | what a square on its corner sweeps, but with a head, with dashes or turned by other than halves | 45/45 | with a head too 44, with dashes too 43, but with its cap 42, turned any way too 39, but not a curve 36, a band always 10                                                                  |

**The box.** Each of its two corners, turned by quarters as the shape is, goes to the whole pixel it
is nearest, a half up. The geometry is worked out for the box that makes. F3 found this of level and
upright strokes and of a slanted line's ends (ADR 0054), whose ends are their box's corners. A bend
tells the readings apart: it is as far along the new box as it was along the old one, so it lies
between the pixels. A path that states no `@w` and `@h` has its points in EMU from the box's corner,
and keeps them.

**One pixel wide.** A table's thin line has the same figure (ADR 0070): half a pixel to either side
on the axis it goes less far along, and a point half a pixel long past either end on the other. It
is that whatever the cap and the join, along a closed outline and along a curve. So a slanted line
has as much ink as it goes along one axis, where a band has as much as it is long.

**In a shape turned by other than quarters a line lies where it is turned to**, as wide as it is
written and a pixel at least (28/28). Whole pixels of pen fit 20 there and the pixel grid 8.

**What each `a:path` paints of a line is one figure** to whatever shows through it: its runs, rails,
dashes and heads (19/19). One path lies over another, so two crossing in one `a:path` are even and
two in two are darker where they cross. Everything as one fits 17, opaque and thinned after 10, and
every figure over the last 1.

**A curve is halved until it bends a quarter of a pixel or less** on either axis at each of its
control points, and drawn as those chords (11/11). As near to its chord fits 7 and not cut at all 0.
A quarter turn is one cubic whose control points lie 4/3 × (√2 − 1) radii along.

**What is round is cut into such cubics in two ways.** An arc of a path is cut a quarter turn at a
time from where it begins, and the rest is the last of them (C15, 15/15). The turn is that of the
circle its ellipse is a stretched one of. A round join or a round cap is cut into the fewest equal
ones (6/6; as an arc is 0, where it is level or upright 0).

**It goes along a curve in steps** (10/10), each half of the one before while the curve bends too
far, and how far a step goes is cut down at every halving to 1/1024 of a sixteenth of a pixel. It
shows where a chord ends on the turn between two sixteenths, as the middle of an S in a turned shape
does. Cut down to 1/8192 fits 4 of the 10 turned curves, and so does not at all.

The way to look at both came from the rasteriser Microsoft publishes with WPF (`dotnet/wpf`, MIT),
read to understand and not copied; the numbers are C13's.

## An inset pen

ADR 0023 said that `algn="in"` lies inside the geometry. F3 found it a pixel outside. Both read a
rectangle, which goes round to the right and turns one way at every corner. That is why both are
right, and why neither says what an inset pen is.

**It is a pen twice as wide of which the right half is painted**: right by the way the line runs,
before its shape is mirrored. Heads, dashes, square caps and rounds are the wide pen's.

| question                                        | the rule                                                                     | fits  | the rivals                                                                |
| ----------------------------------------------- | ---------------------------------------------------------------------------- | ----- | ------------------------------------------------------------------------- |
| where the pen is on a line, and what is counted | the right half of a double pen, turned and mirrored with its shape           | 39/39 | right on the slide 31, its own width's heads and dashes 28, on the line 0 |
| where it is on a closed outline                 | on the right too: inside one that goes round to the right, outside any other | 20/20 | inside either 11                                                          |
| where a line doubles back                       | straight across from side to side                                            | 5/5   | joined as its join says 0                                                 |
| what it goes along on a curve                   | its chords, cut of points on sixteenths of a pixel                           | 36/36 | chords of the points as they lie 0, the curve 0                           |
| where both its sides go straight on             | under a round join, round a turn whose cosine is 0.99 or more                | 16/16 | under any join 15, where a mitre comes to a quarter pixel 14, nowhere 10  |
| how much larger an outline is drawn             | see below                                                                    | 37/37 | six others 25 to 36, not at all 6                                         |

**The line is cut into chords first** and everything else is done to those: the outline is drawn
larger before the cut, the heads are fitted after it, and a closed outline's dashes begin at its
last chord. At a slight turn a side goes on from beside the end of the leg the line came along, and
not from where the two would meet.

It is a figure and not a clip. A turn to the right crosses itself, so its two sides are simply
joined. A turn to the left opens a gap, which is filled as the join says. A pen wider than its shape
is painted past the other side of it, with what it goes round twice left out.

**An outline that turns one way at every corner, alone in its `a:path`, is drawn larger each way of
its shape by a pixel, or by its pen where that is less.** The rivals are each way of the slide, 31;
the shape's box and not the outline's, 35; always by a pixel, 30; its corners moved, 25; only an
outline that goes round once, 36; every closed one, 32. This is F3's 48 of 48 for the rectangle, and
it answers ADR 0054's sixth open question.

## A picture's border (C15)

C15 has PowerPoint draw a solid border on 392 pictures: every preset a picture can be cut to, two
ways each, and custom paths made to tell one reading from another. An EMF export holds what its pen
was drawn along, corner for corner.

**It is the outline of what the picture holds together with its own lines, half the pen to both
sides.** So a border lies wholly outside its picture. ADR 0037 had it as the outer half of a pen
twice as wide, which is the same along a side and not at a corner. This answers ADR 0037's third
open question.

| question                                 | the rule                                                                         | fits    | the rivals                                                                              |
| ---------------------------------------- | -------------------------------------------------------------------------------- | ------- | --------------------------------------------------------------------------------------- |
| where the pen is on a preset             | half its width off the path                                                      | 312/312 | on the path 0, all of its width off 0                                                   |
| what a path holds                        | what is inside an odd number of its closed runs                                  | 6/6     | what they go round more one way than the other 3, nothing 3                             |
| to which sides its lines are widened     | to both, so that a hole is lined on its inside too                               | 3/3     | out of what it holds alone 0                                                            |
| the inside of a corner                   | straight from the end of one side to the start of the next                       | 41/41   | by way of the corner 17, where the two cross 11                                         |
| the outside of one                       | each side on to where they meet, or to eight halves of the pen from it if nearer | 12/12   | cut straight across there 2; bevelled, met however far, round 0                         |
| an open run that comes back to its start | has no ends, and holds nothing                                                   | 3/3     | has two ends 0, is a closed one 0                                                       |
| how an arc is cut                        | in quarters of its ellipse's circle from where it begins                         | 15/15   | in quarters by the angle of its rays 9, at its ellipse's axes 6, in equal parts 0 and 0 |

Each `a:path` is lined by itself, in file order. Each of its rings goes round to the right from its
topmost point, the leftmost of those, and the last to begin is painted first. Dashes begin with a
ring's last edge, as an outline's do (C13, 39/39). The join, its limit, `algn="in"` and
`fill="none"` change nothing, and a path that says `extrusionOk="0"` is lined on its own line, as a
shape's is.

A hole narrower than the pen keeps a false hole in its middle, because its corners are joined
straight on the inside. We draw that too.

## What the renderer draws

- **A head is a path in its line's own space.** An SVG marker has its own user space, points along
  the tangent and cannot cut its line. As a path, a gradient runs through the line and its head as
  one.
- **Where nothing shows through, one line is several nodes**; where something does, they are drawn
  opaque in one group that is then thinned, which is one figure.
- **A line's flat end runs on out of sight under a stealth**, half way to where the head is no wider
  than the line. Two antialiased edges on one place let the slide through as a seam.
- **Dashes stay the browser's.** Where a square cap lengthens a line's first and last dash, those
  two are drawn whole, and the browser dashes what is between them.
- **An inset pen is a filled band** along the chords of its line.
- **A picture's border is a stroke along its rings**, with nothing clipped.
- **The rings are found by snap rounding** (Hobby 1999). Every corner is a whole number of half EMU,
  and a side also goes through every corner it passes within half a unit of. Then one level line
  goes down over all sides and counts how often the rings go round what is beside each. Cutting
  sides only where they cross has no end where several lie all but on one another, because each cut
  moves a side and so makes new crossings. A border of 500 curves takes half a second, and one of
  4,000 five.
- **A line in its box on whole pixels is antialiased.** That is every open line, and an outline with
  an inset pen or round-capped dashes. A closed outline and a fill are as ADR 0054 has them
  (question 3).
- **A line a pixel wide is filled**: an outline to each stretch that goes on one way, all of them
  wound alike, so that they are one where they meet. The node keeps its pen, with no width.
- **A curve a pixel wide, under an inset pen or dashed with a square cap is cut where PowerPoint
  cuts it**, on the slide's axes, but in exact numbers and not on its sixteenths: a control point is
  up to 1/16 of a pixel off, a chord's end 1/32 and the outline's corner 1/16. So a pixel is up to
  one of its four rows of samples off. Where no width is named a pixel is a quarter of a point, that
  of a slide 3,840 wide.
- **No curve is cut finer than that.** Over C13's 55 pictures of such curves, weighed by its
  samples, these chords are 132 pixels' worth of grey off. Halved until they bend a quarter as much
  they are 456 off, a sixteenth 553, and a sixty-fourth 569. A finer cut also costs more: with 64
  chords to every curve, however short, a thin scribble of 300 curves was 1,029 KiB of markup where
  it is 141, and a dashed one of 3,000 under an inset pen was 6,070 KiB in nine seconds where it is
  1,036 in a sixth of one.
- **A wider curve is the browser's own**, and PowerPoint's chords lie up to 3/16 further from it
  (question 10).
- **A line of more than 50,000 dashes is solid.** Each dash of an inset pen is a figure, and a file
  can ask for millions of them: one whose dashes were a ten-thousandth of its pen came to 194 MB.
  Skia gives a line's dashes up past a million, for the same reason (`SkDashPath.cpp`).
- **A line at no named scale** is drawn as wide as it is written, where it lies.

**Gate 3.** A line on whole pixels has other numbers at every zoom, and a pen that is a pixel wider
has longer dashes. Each path that lies on one picture's pixels says so (`data-device`), and the gate
compares everything else of it: that it is there, and its paint. Of a head it compares the commands
too. How many dashes a line has and whether its heads leave any of it are masked too, and so is
whether it is a pixel wide and filled or wider and stroked, where both are of one ink. On a 2x
display the strip is held to the same, since a thumbnail 68 pixels tall has 136 rows there where the
zoom has 135.

## What the renderers had wrong

1. A line ran to its end under every head, so its flat end showed past the point.
2. A square cap ran half a pen past that.
3. A head pointed along the line's last tangent.
4. A stealth's notch was a quarter of its length at every size.
5. An open arrow had a triangle's sizes.
6. … its corner was round, and half a pen back.
7. … and its stroke was the head's pen, two points on a hairline.
8. Every `a:path` of a shape took both heads.
9. … and only the first and last run of it.
10. Dashes were counted from under the head.
11. A dashed line with a square cap ended where it was written, not half a pen on.
12. A closed outline's dashes began at its first point.
13. … and its round-capped ones a pen early.
14. A slanted line lay between the pixels.
15. … and the bends of a level and upright one did not.
16. An odd pen's first and last column were whole and not half.
17. A slanted line a pixel wide was up to 1.4 times as dark.
18. A level line's round caps had hard edges.
19. A line in a turned shape was whole pixels wide.
20. A straight line with an inset pen was not drawn: its clip was the area inside it.
21. An inset pen lay inside an outline whichever way it goes round.
22. An outline under an inset pen was not drawn larger.
23. … and its dashes and heads went along a curve and not its chords.
24. What showed through a line was darker under its head and between its rails.
25. The border of a picture that is not a rectangle was the outer half of a pen twice as wide, with
    that pen's corners, and dashes that began where the path does.
26. A dash or a gap of less than a thousandth of the pen was as short as it is written, so that a
    dash of nothing was not drawn.

## What moved in the public API

`@pptx-studio/paint` has `lineHead`, `headPens` and the tables they read in place of
`markerGeometry`, `markerPen`, `markerOvershoot` and `MARKERS`, which described an SVG marker.
`devicePen` says whether its shape is turned, and `deviceStrokeWidth`, which was its width, is gone.

## Open questions

1. **What box a line's gradient is laid over.** One ramp runs through a line and its head, which
   answers the last of ADR 0054's tenth question: 561 colours along a line and its triangle lie on
   one ramp to 0.0024 of it. The box of that ramp is not the shape's, which is what we lay it over.
   By a scratch deck of 14 lines it is a loose one round what is painted: half a pen past an outline
   each way, inset or not; 0.71 of a pen past a square cap; half an oval past the end it is on;
   nothing before a flat start and half a pen past a flat end; 60.4 pt past the end under a triangle
   60 pt long. A level line with a ramp across it is the case that shows: PowerPoint paints the ramp
   over the pen's width, and we paint the last stop, because the shape's box has no height.
2. **A line with several rails.** An ordinary shape's compound line is still one rail (ADR 0023).
   C13's `v-double` and C11's tables say how PowerPoint draws the rails.
3. **Closed outlines, fills and pictures are not in their box on whole pixels.** The rule is theirs
   too. C13's thin outlines follow it, and so do all 192 of F3's readings of a fill's and a
   picture's edges, and all 72 of an ellipse's: what ADR 0054 found of the top of a curve is C12's
   sampling, whose first row an apex misses. Of a rounded rectangle's 72 only 48 follow. In the rest
   a straight edge misses that row too, and nothing measured says why. The renderer draws all of
   them as ADR 0054 has it. The rule for every shape changes nearly every recorded picture, so
   `docs/plan/phases.json` carries it.
4. **A see-through gradient or pattern line with a head** is darker where the two overlap: an
   opacity that varies along the line cannot be taken out of its nodes without a mask.
5. **A shape's own gradient or pattern line.** A table's is drawn as wide as it is written, and with
   an inset pen counts its dashes in half its width (ADR 0070). Whether a shape's does is not asked.
6. **Edges that meet on a slant.** Where the edges of two SVG figures cross in one pixel up to a
   quarter of its ink is missing, as at the back of a head on a slanted line, and under a `sm`
   stealth there is no room for the line to run on out of sight.
7. **A preset `line` of no length** has a head turned by rounding noise in PowerPoint. A custom
   geometry with two equal points draws nothing, and so do we for both.
8. **A closed preset of no height under an inset pen** is not flat to PowerPoint, which draws its
   sides a pixel apart. A custom geometry with the same corners is flat, and that is what we draw.
9. **A custom dash of nothing.** With `d="0" sp="0"` PowerPoint draws half of every pixel. We draw a
   solid line, as SVG does.
10. **Curves kept as PowerPoint keeps them.** Weighed by area as a browser does it, C13's 55 curves
    are 664 pixels' worth of grey off, and would be 548 off with their corners on its sixteenths. A
    wider curve on its line is the browser's own, and what that costs is not counted.
11. **Where an arc brings a run back to its start.** In PowerPoint's single-precision numbers a side
    of next to nothing can be left there, and its pen turns a corner on it. Twelve of C15's pictures
    have one (`round2SameRect`, `round2DiagRect`, `snipRoundRect`, `flowChartOnlineStorage`,
    `flowChartMagneticDrum` and `leftCircularArrow` among them), and our border is 0.14 to 4.72
    points off its corner there.

## Verification

- **Tests from the fixtures.** The tests beside `packages/render-svg/src/line-ends/` paint every one
  of the 569 lines again from its markup. The 212 of `figures` are compared corner for corner. The
  others are compared pixel for pixel, weighed by C12's samples, and are one grey of 255 off at
  most, but for what the renderer draws otherwise on purpose: the double line (question 2), the two
  closed outlines a pixel wide (question 3), and curves, which are one row of a pixel's samples off
  at most. Those beside `packages/render-svg/src/picture/` compare the borders of C15's 392 pictures
  corner for corner, but for the twelve of question 11. Each rival's score is in the fixture, and a
  test holds it under the winner's. `packages/paint/src/lines/ends.test.ts` holds the heads' numbers
  to C13's corners and C4's silhouettes.
- **In a browser** each of the 311 pictures of `pixels`, `thin` and `inset` is nearer PowerPoint's
  than the same line drawn where the file has it, or is the same line where that is on the pixels
  already. The 46 of `curved` are judged in PowerPoint's samples alone, because where a curve is cut
  is worth less than the way a browser weighs a pixel. The ten of them that no box moves are nearer
  than the same curve cut finer.
- **The browser's own arithmetic.** Chromium is asked how long each run is, where a point lies on it
  and which way it goes, and `track.test.ts` holds the walk along a line to that. An SVG path
  answers in single precision.
- **What later readings of the code found.** Every test passed while a curve was cut into 64 pieces
  however short it was, while a file could ask for millions of dashes, and while a picture's border
  took time by the square of its outline: 29 seconds for 500 curves, and no end for a bundle of
  sides a few units thin. No probe held such a file. All of them have tests of their own now.
- **The rings against counting.** In 103,000 random tangles, bundles of upright, level and slanted
  sides among them, 3.9 million points near the sides and anywhere are held as counting the turns
  round them says. The rings round what the rings hold are those rings, in every one.
- **PowerPoint's own pixels, Gate 3 and the baselines** are in ADR 0070, which this lands with.
- **Mutants.** 709 small changes of the code of lines, picture borders and Gate 3's mask, one at a
  time: 651 are caught. The other 58 change nothing that shows. Nineteen cost time alone, fourteen
  move an exact limit, eleven say the same another way, ten are defaults nothing reads, and four are
  one unit of a 12,700th of a point or a slack of a millionth. One of the fourteen decides which
  pass a ring begins at that touches its own top, and no measurement tells.
