---
'@pptx-studio/paint': minor
'@pptx-studio/render-svg': minor
---

Lines end, bend and turn where PowerPoint draws them, checked against 569 lines it drew and the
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
