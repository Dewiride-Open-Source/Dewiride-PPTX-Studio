---
'@pptx-studio/paint': minor
'@pptx-studio/render-svg': minor
---

Shadows, glows, blurs and soft edges are drawn as PowerPoint draws them, checked against 241 drawings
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
