# 0067 — Every baseline follows from the face

Date: 2026-12-25
Status: **accepted** — over 540 probes in 23 faces, one rule gives the height of a block's last line
and one the baseline of every line, 347 of 347 each. Both come from the typeface's own box, which a
browser reports. A table cell's text lands where a text box's does, 347 of 347. The renderers had
fifteen mistakes in how a body's lines are broken, spaced and placed, and the HTML layer had small
text up to 3 px too low. All are fixed. The fidelity grids are packed to a tenth of their size.

**Part of sub-phase 4.4.** A table row is as tall as the text in it, so 4.4 needs the height of a
block of text before it can place a single border. ADR 0030 could give that height for six faces,
from a table of measured numbers, and refused every other. ADR 0034 placed the baseline by a rule it
had only measured at single spacing. This replaces both, and it is a change of its own because it
moves ordinary shape text too. The tables follow it.

Code: `packages/text/src/lines/{baseline,break,autofit}.ts`, `packages/text/src/frames/frame.ts`,
`packages/render-svg/src/text/{lines,layout,resolve,emit}.ts`,
`packages/render-dom/src/text/layer.ts`, `tools/fidelity/metric/grid.ts`,
`tools/ground-truth/text/line-spacing/`. Fixture: `corpus/ground-truth/line-spacing.json`.
Changeset: `.changeset/every-baseline-follows-from-the-face.md`.

---

## T15 — the probes

28 packages, one question a slide. A control deck is read first and last in every session, and the
analysis refuses a session in which PowerPoint did not lay it out the same twice.

| group     | slides | what is on one                                                                                          |
| --------- | ------ | ------------------------------------------------------------------------------------------------------- |
| rows      | 347    | one face at one spacing: two lines from the top of a text box, two up from the bottom, two in a cell     |
| outer     | 36     | two paragraphs with space before and after, `@spcFirstLastPara` on and off, three anchors                |
| stacks    | 33     | breaks, empty paragraphs, percentage space, and which paragraphs draw a bullet or take a number          |
| justified | 3      | a line ended by a break, then the paragraph's last, under each justifying alignment                      |
| bodies    | 121    | wrapping, indents, `marR`, lines of several faces, bullets, and the five directions that turn the glyphs |

The faces run from MS Gothic, whose descent is 14% of its box, to Javanese Text, at 45%. The rows
cover ten percentages from 50 to 300 in every face, the whole percent either side of each face's own
threshold, and three exact spacings.

**Instruments.** Baselines come from `Slide.Export(path, 'EMF')`, which records where every string
starts to 0.12 pt. Heights come from `TextRange.BoundHeight`, and a row's from the object model. The
faces' boxes come from Chromium, because the browser is what ships. PowerPoint 16.0 build 20625,
Chromium 153.

Every rule below was scored against the readings somebody would have written instead, with the other
rules at their winners. The analysis throws if a rule misses one probe or a rival fits them all.

## The last line, and every baseline

With `D = 1.2 × size × descent ÷ (ascent + descent)`, the descent of a natural line:

```
last line = ¾ × advance + min(D, 0.3 × size)
            and the whole advance while that is at most the larger of 1.2 × size and 4 × D
baseline  = last line − D, below the top of its line: every line, not only the last
```

| the last line                      | fits    |
| ---------------------------------- | ------- |
| **as above**                       | 347/347 |
| whole up to single spacing only    | 303/347 |
| `D` uncapped                       | 198/347 |
| the whole advance                  | 99/347  |
| Arial's numbers for every face     | 84/347  |

| the baseline                                      | fits    |
| ------------------------------------------------- | ------- |
| **`D` above the bottom of a line trimmed so**     | 347/347 |
| three quarters down                               | 165/347 |
| `D` above the next line                           | 99/347  |
| the face's share of the advance, as ADR 0034 had it | 44/347  |
| CSS half-leading                                  | 4/347   |

The rule reads the box as a proportion. ADR 0030 looked for its numbers in the box's descent alone,
did not find them there, and concluded that no browser could supply them. The two it tabulated for
six faces are `min(D, 0.3)` and `max(1.2, 4D)`.

**A cell is a text box.** Both the first baseline and the block's height are the same in a cell as in
a text box, on every row. Whatever 4.4 finds about a row, it is not about its text.

**Gabriola is the one exception.** PowerPoint divides its line at 0.185 where the browser's box says
0.316. With that number every rule fits it. Nothing the browser reports gives it away, so Gabriola
draws low.

## What shares a line

A line of several faces takes the tallest part above the baseline and the deepest below. Each run is
divided by its own face, at the size it is drawn: two thirds for a shifted run, four fifths for small
capitals. The paragraph's mark counts too, on the line it closes. It has its own face, the size the
run before it asks for, and its own shift.

| whose box divides the line                            | fits  |
| ----------------------------------------------------- | ----- |
| **every run as drawn, and the mark**                  | 39/39 |
| … and the mark on every line                          | 37/39 |
| … and the mark and the bullet                         | 37/39 |
| … and the mark, unshifted                             | 36/39 |
| every run as asked, and the mark                      | 36/39 |
| … and the mark, at the drawn size of the run before it | 34/39 |
| … and the mark, at its own size                       | 31/39 |
| … and the mark, at the line's size                    | 28/39 |
| every run as drawn, no mark                           | 24/39 |
| the boxes, not their proportions                      | 10/39 |
| the largest run, as the renderer had it               | 8/39  |

A bullet never counts, whatever its face and size. In one face at one size all eleven agree, which is
why nothing noticed.

## Breaks, empty paragraphs and the space between

| question                                       | rule                                                                                | fits  | rivals     |
| ---------------------------------------------- | ----------------------------------------------------------------------------------- | ----- | ---------- |
| an empty line inside a paragraph               | the size of the break that ends it                                                  | 6/6   | 2, 2       |
| the empty line a paragraph ends on             | `a:endParaRPr`'s size, or the last break's                                          | 5/5   | 2, 3       |
| an empty paragraph with no mark                | the mark of the paragraph before it; 18 pt if it is the first                       | 6/6   | 1, 3       |
| its space before and after                     | paid like any other's                                                               | 3/3   | 0          |
| space as a percentage                          | of the natural line it touches: the first line's before, the last line's after      | 5/5   | 3, 3       |
| which paragraphs draw a bullet                 | any that holds a character or a break                                               | 6/6   | 4, 5       |
| which take a number                            | the same; an empty one neither counts nor restarts the list                         | 2/2   | 1          |
| `@spcFirstLastPara` on                         | the first space is above the first line, the last below the last, which stays whole | 36/36 | 21, 24, 30 |
| … off                                          | both are dropped and the last line is trimmed                                       |       |            |
| a justified line ended by a break              | stretched; only the paragraph's own last line is not, and `dist` stretches that too | 3/3   | 1, 1       |

ADR 0030 says the first line keeps to the frame's top with the flag on. It does not. `BoundTop` is
the top of the block, which is above that space, and I read it as the line's.

## Where a line starts

| question                       | rule                                                                                   | fits  | rivals |
| ------------------------------ | -------------------------------------------------------------------------------------- | ----- | ------ |
| what the first line wraps in   | the column past its own start, whatever put it there: an indent, a hang or a wide number | 16/16 | 9, 9   |
| a bullet under `ctr` and `r`   | keeps its distance from the text                                                       | 6/6   | 2      |
| `@marR`                        | narrows the column                                                                     | 6/6   | 0      |

## Turned and stacked lines

- **`eaVert` and `mongolianVert`.** The line is split in half, not by its face. An upright glyph is
  centred on that middle, and a sideways run has its baseline half of `ascent − descent` below it,
  each by its own face and size. A bullet is set the same way, and an East Asian one stands upright.
  26 of 26; centring on half the advance fits 12, and leaving a bullet on the text's baseline 16.
- **`wordArtVert` and `wordArtVertRtl`.** A column is its widest cell times the line spacing, split in
  half, and an empty paragraph has a column of its mark's cell. 12 of 12, against 4 with the spacing
  ignored, which is what ADR 0040 shipped.
- **Where lines stack from the left**, in `mongolianVert` and `wordArtVert`, a paragraph's space after
  comes first and its space before last. 16 of 16 against 8.

## What the renderer had wrong

Every one of these was mine, and every one was in the released packages.

1. `a:br` did not end a line, and two in a row were one.
2. A block was anchored by the height of an untrimmed last line, and `@spcFirstLastPara` was ignored.
3. A baseline was right at single spacing only.
4. A size under `@fontScale` was not rounded to a whole point, and `@lnSpcReduction` multiplied the
   spacing where it is subtracted from it.
5. An empty paragraph skipped its space, drew a bullet and took a number.
6. Percentage space was a percentage of the paragraph's largest size.
7. The first line wrapped at the column less `@marL`, whatever its indent or its bullet.
8. A bullet stayed at the margin under centred and right-aligned text.
9. `@marR` was ignored.
10. A line of several faces was divided by its largest run's.
11. Vertical East Asian text was centred at single spacing only.
12. A WordArt column ignored line spacing and empty paragraphs, and paragraph space was on the wrong
    side where lines stack from the left.
13. An empty paragraph with no mark of its own was 18 pt.
14. In the HTML layer, small text, lines of several faces and bullets of another face or size sat on
    the wrong baseline.
15. In vertical text, a bullet of another size sat on the text's baseline and an East Asian one lay
    on its side.

`packages/render-svg/src/text/lines.ts` now sets a body's lines and `layout.ts` places the block they
make. A table needs the two apart: a row's height comes from the first and a cell's anchor from the
second.

## The HTML layer

ADR 0034 said this layer's baselines were within one CSS pixel. I measured 1,920 mixtures of faces,
sizes and spacings in Chromium, and they were not:

| how a line is built                                         | drift, CSS px   | over 1 px |
| ----------------------------------------------------------- | --------------- | --------- |
| as released: the page's 16-px font on the line itself       | up to 3.06 low  | 611       |
| `font-size: 0` on the line                                  | −1.35 to +0.36  | 91        |
| **an empty box as tall as the line, hung from the baseline** | −0.015 to +0.015 | 0         |

Chromium rounds a font's ascent to whole pixels before it lays a line out. The empty box is what the
line is laid out by, and everything beside it has `line-height: 0`, so no font's rounding reaches the
line. The box is exact while the baseline is at least half of `ascent − descent` below the line's
top, which holds above about 40% spacing. Below that, text overlaps itself anyway.

## The fidelity grids are packed

The corpus was at 16.0 of its 16 MiB. ADR 0064 left the cap as a decision for the owner, and none is
needed: 8.1 MB of it was PowerPoint's reduced grids, uncompressed. `.ppt.grids` is now version 2, six
bytes of header and one zlib stream. All 655 grids decode to the same values, 8,139,547 bytes became
802,615, and the corpus is 9.1 MiB. The reader refuses version 1.
