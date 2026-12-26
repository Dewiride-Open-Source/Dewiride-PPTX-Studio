# @pptx-studio/render-dom

The live renderer: one `<svg>` per slide, built as real elements.

Sub-phase 2.10. Every fact about DrawingML this package draws on lives in
[`@pptx-studio/render-svg`](../render-svg#readme) and was measured against Microsoft PowerPoint in
experiment C6.

## One tree, two renderers

The plan asks for two renderers "over the same layout engine", so that a thumbnail and the editor
cannot disagree about what is on the screen. Sharing a _layout_ is not enough for that on its own:
emitting a `<linearGradient>` twice, once as text and once through `createElementNS`, is two chances
to write the same gradient wrong in two different ways.

So the shared surface goes a level deeper. `render-svg` builds a node tree and serialises it; this
builds the identical tree and instantiates it. The suite asserts that the browser's own
`XMLSerializer` over the mounted nodes returns the string emitter's output character for character.

## The namespace

`document.createElement('path')` makes an HTML element that happens to be spelled `path`, and it
draws nothing at all — silently, with no error anywhere. Every element here goes through
`createElementNS`. Attributes are the mirror image: they belong to no namespace and go through plain
`setAttribute`.

The suite runs in real Chromium rather than jsdom, which is the repository's standing choice and
earns it here: the test calls `getTotalLength()` on the mounted path, which an HTML element cannot
answer.

## Zoom is a mount at that width, never a re-layout

The mounted `<svg>` carries a `viewBox` in EMU and is sized in CSS pixels. Text is laid out once, at
one point size, so its line breaks are the same at every zoom: font metrics are not linear in point
size, and a renderer that laid out again per zoom level would change them. Strokes are rounded to the
device pixels of the mounted width, as PowerPoint rounds them, so a zoom is another `mountSlide`.

## Using it

```ts
import { mountSlide } from '@pptx-studio/render-dom';

const mounted = mountSlide(host, slide, { cx: 12192000, cy: 6858000 }, { width: 960, height: 540 });
mounted.element(shape.cNvPrId); // the element drawing one shape, for hit-testing
mounted.placed; // where every shape went, as layoutSlide returns it
mounted.unmount();
```

`document` may be passed explicitly, because this package has to work in a Web Worker with no global
one — and because a test that has to stub a global is a test that can pass for the wrong reason.

## What it does not do yet

Selection and gestures (Phase 5), typing (Phase 6) and slide virtualization (12.1). The host is
emptied on mount; anything a caller wants beside the slide is a sibling of the host, not a child of
it.

## The text layer

`mountTextLayer` builds an HTML layer over the slide from the identical `TextBlock`
`@pptx-studio/render-svg` emits: one div per shape or table cell, one per line, a span per piece, and
the very nodes the SVG draws its rules and highlights with. Real text nodes, so selection, an IME and a
screen reader all work on them.

```ts
import { layerBlocksOf, mountTextLayer } from '@pptx-studio/render-dom';

const layer = mountTextLayer(host, layerBlocksOf(mounted.placed, text), { widthPt, heightPt });
layer.element(shape.cNvPrId); // the text of a shape
layer.element(table.cNvPrId, { row: 1, col: 2 }); // of one cell, by where it starts in the grid
```

`layerBlocksOf` puts a table's cells in the order they are read, row by row, which is not the order
they are painted in.

There is one set of line boxes and both renderers read it, which is what stops them drifting. A
browser would put an inline baseline a half-leading plus an ascent below the line box, from font
metrics it has rounded to whole pixels, so no `line-height` is exact. Each line starts instead with
an empty box, taller than any glyph beside it, that holds the baseline down, and everything beside it
has `line-height: 0`. That puts every baseline within 0.001 of a pixel of the layout's, measured over
1,920 mixtures of face, size and spacing.

Every block, line and upright glyph is placed by a `transform`. A browser paints text that `left` and
`top` place on the nearest whole pixel, and a `transform` it leaves alone.

The page's own text styles stop at the layer. It takes its colour and its visibility from the page and
nothing else.
