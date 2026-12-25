# 0067 — Every baseline follows from the face

Date: 2026-12-25
Status: **accepted** — one rule gives the height of a block's last line and one the baseline of every
line, 360 of 360 each over 24 faces. Both come from the typeface's own box, which a browser reports.
516 whole text boxes then settle the rest of a line: what shares it, where it may end, where it
starts, what stretches, and where its underlines and highlights go. A table cell's text lands where a
text box's does, 360 of 360. The renderers had 34 things wrong, all fixed. The fidelity grids are
packed to a tenth of their size.

**Part of sub-phase 4.4.** A table row is as tall as the text in it, so 4.4 needs the height of a
block of text before it can place a single border. ADR 0030 could give that height for six faces,
from a table of measured numbers, and refused every other. ADR 0034 placed the baseline by a rule it
had only measured at single spacing. This replaces both, and it is a change of its own because it
moves ordinary shape text too. The tables follow it.

Code: `packages/text/src/lines/{baseline,break,autofit}.ts`,
`packages/text/src/runs/{languages,decoration}.ts`, `packages/text/src/frames/frame.ts`,
`packages/render-svg/src/text/{pieces,align,decoration,lines,layout,resolve,emit}.ts`,
`packages/render-dom/src/text/layer.ts`, `tools/fidelity/metric/grid.ts`,
`tools/ground-truth/text/line-spacing/`. Fixture: `corpus/ground-truth/line-spacing.json`.
Changeset: `.changeset/every-baseline-follows-from-the-face.md`.

---

## T15 — the probes

30 packages, one question a slide, 947 slides. A control deck is read first and last in every
session, and the analysis refuses a session in which PowerPoint did not lay it out the same twice.

| group  | slides | what is on one                                                                                                 |
| ------ | ------ | -------------------------------------------------------------------------------------------------------------- |
| rows   | 360    | one face at one spacing: two lines from the top of a text box, two up from the bottom, two in a cell           |
| outer  | 36     | two paragraphs with space before and after, `@spcFirstLastPara` on and off, three anchors                      |
| stacks | 35     | breaks, empty paragraphs, percentage space, and which paragraphs draw a bullet or take a number                |
| bodies | 516    | a whole text box: wrapping, alignment, justification, languages, faces, bullets, directions, rules, highlights |

The faces run from MS Gothic, whose descent is 14% of its box, to Javanese Text, at 45%. The rows
cover ten percentages from 50 to 300 in every face, the whole percent either side of each face's own
threshold, and three exact spacings.

**Instruments.** `Slide.Export(path, 'EMF')` records every string, rule and highlight in the order
drawn: where a string starts to 0.12 pt, and a rectangle's corners. Heights come from
`TextRange.BoundHeight`, and a row's from the object model. The faces' boxes come from Chromium,
because the browser is what ships. PowerPoint 16.0 build 20625, Chromium 153.

PowerPoint carries state from slide to slide: once it has drawn Thai, or a letter with a combining
accent, it draws later text of that formatting as glyph ids and may set it as shaped text too. So the
shaped probes are a deck of their own, read last.

Every rule below was scored against the readings somebody would have written instead, with the other
rules at their winners. The analysis throws if a rule misses one probe or a rival fits them all.

## The last line, and every baseline

With `D = 1.2 × size × descent ÷ (ascent + descent)`, the descent of a natural line:

```
last line = ¾ × advance + min(D, 0.3 × size)
            and the whole advance while that is at most the larger of 1.2 × size and 4 × D
baseline  = last line − D, below the top of its line: every line, not only the last
```

| the last line                   | fits    |
| ------------------------------- | ------- |
| **as above**                    | 360/360 |
| whole up to single spacing only | 316/360 |
| `D` uncapped                    | 211/360 |
| the whole advance               | 101/360 |
| Arial's numbers for every face  | 86/360  |

| the baseline                                        | fits    |
| --------------------------------------------------- | ------- |
| **`D` above the bottom of a line trimmed so**       | 360/360 |
| three quarters down                                 | 176/360 |
| `D` above the next line                             | 101/360 |
| the face's share of the advance, as ADR 0034 had it | 45/360  |
| CSS half-leading                                    | 4/360   |

The rule reads the box as a proportion. ADR 0030 looked for its numbers in the box's descent alone,
did not find them there, and concluded that no browser could supply them. The two it tabulated for
six faces are `min(D, 0.3)` and `max(1.2, 4D)`.

**A cell is a text box.** Both the first baseline and the block's height are the same in a cell as in
a text box, on every row. Whatever 4.4 finds about a row, it is not about its text.

**Gabriola is the one exception.** PowerPoint divides its line at 0.185 where the browser's box says
0.316. With that number every rule fits it. Nothing the browser reports gives it away, so Gabriola
draws low.

## What shares a line

**Its height** is 1.2 of the largest size drawn on it. A shifted run is drawn at two thirds, the
lowercase of small capitals at four fifths, and a shift never shrinks small capitals again. The
spaces a line wraps at count.

**The mark that closes a row counts too**, whether it is a break or the paragraph's end. It has its
own face, the size the run before it asks for, and its own shift.

| whose size                                                    | fits  |
| ------------------------------------------------------------- | ----- |
| **every character as drawn, and the mark**                    | 19/19 |
| … small capitals shrunk again by a shift, or no hanging space | 17/19 |
| … the mark at its own size, or unshifted                      | 16/19 |
| … no mark                                                     | 11/19 |
| the largest size asked for                                    | 9/19  |

**Its baseline.** A line of several faces takes the tallest part above the baseline and the deepest
below, each run divided by its own face at the size drawn.

| whose box divides the line                             | fits  |
| ------------------------------------------------------ | ----- |
| **every run as drawn, and the mark**                   | 39/39 |
| … and the mark on every line                           | 37/39 |
| … and the mark and the bullet                          | 37/39 |
| … and the mark, unshifted                              | 36/39 |
| every run as asked, and the mark                       | 36/39 |
| … and the mark, at the drawn size of the run before it | 34/39 |
| … and the mark, at its own size                        | 31/39 |
| … and the mark, at the line's size                     | 28/39 |
| every run as drawn, no mark                            | 24/39 |
| the boxes, not their proportions                       | 10/39 |
| the largest run, as the renderer had it                | 8/39  |

A bullet never counts, whatever its face and size. In one face at one size all eleven agree, which is
why nothing noticed.

## Breaks, empty paragraphs and the space between

| question                           | rule                                                                                | fits  | rivals     |
| ---------------------------------- | ----------------------------------------------------------------------------------- | ----- | ---------- |
| an empty line inside a paragraph   | the size of the break that ends it                                                  | 6/6   | 2, 2       |
| the empty line a paragraph ends on | `a:endParaRPr`'s size, or the last break's                                          | 5/5   | 2, 3       |
| an empty paragraph with no mark    | the mark of the paragraph before it; 18 pt if it is the first                       | 7/7   | 1, 4, 6    |
| its space before and after         | paid like any other's                                                               | 3/3   | 0          |
| space as a percentage              | of the natural line it touches: the first line's before, the last line's after      | 5/5   | 3, 3       |
| which paragraphs draw a bullet     | any that holds a character or a break; a run with no character is no run            | 7/7   | 4, 6, 6    |
| which take a number                | the same; an empty one neither counts nor restarts the list                         | 2/2   | 1          |
| `@spcFirstLastPara` on             | the first space is above the first line, the last below the last, which stays whole | 36/36 | 21, 24, 30 |
| … off                              | both are dropped and the last line is trimmed                                       |       |            |

ADR 0030 says the first line keeps to the frame's top with the flag on. It does not. `BoundTop` is
the top of the block, which is above that space, and I read it as the line's.

## Where a line may end

**It depends on the language a run is tagged with.** T3 set Japanese as `ja-JP` and English as
`en-US` throughout, so the script and the tag said the same thing, and ADR 0029 took the script. Tag
one text two ways and they part. 40 of 40:

- A mark that may not start or end a line is held to it only if **its own run** is Japanese or
  Chinese, in `@lang` or `@altLang`. The two are inherited like any run property. A Japanese deck
  whose text is tagged `en-US`, which is common, breaks before a `。`.
- One closing comma or full stop hangs past the edge under the same condition. So the last full stop
  of an English sentence takes its word to the next line, where the renderer let it hang.
- A mark is held through the spaces between it and the break, and no line ends right before a space.

| a mark is held                                | fits  |
| --------------------------------------------- | ----- |
| **by its own run's tags, through spaces**     | 40/40 |
| in Korean too                                 | 38/40 |
| by the tags written on the run, not inherited | 37/40 |
| only where no space parts it from the break   | 36/40 |
| by `@lang` alone                              | 35/40 |
| by its neighbour's tags                       | 35/40 |
| in any language, as the renderer had it       | 24/40 |

**A soft hyphen** draws a `-` where a line wraps at it, in its own run. The line pays for it, and
alignment counts it. 9 of 9, against 2 for none, 8 for one at the end of the text, and 7 for one that
alignment ignores.

## Where a line starts

| question                     | rule                                                                                             | fits  | rivals        |
| ---------------------------- | ------------------------------------------------------------------------------------------------ | ----- | ------------- |
| what the first line wraps in | the column past its own start, whatever put it there: an indent, a hang or a wide number         | 18/18 | 11, 11, 16    |
| a bullet under `ctr` and `r` | keeps its distance from the text                                                                 | 6/6   | 2             |
| `@marR`                      | narrows the column                                                                               | 6/6   | 0             |
| what `ctr` and `r` count     | every visible character, a hanging mark included; closing spaces only where nothing wraps        | 18/18 | 5, 9          |
| a line wider than its column | starts at the column where it was wrapped, before it where it was not                            |       | 8, 14         |
| `@anchorCtr`, or all centred | the lines are centred as one block, between the outermost edges of all of them and their margins | 45/45 | 16, 27, 40–44 |

ADR 0029 says a centred line must ignore a hanging mark. It must not. And `@anchorCtr` had one probe,
of left-aligned text, where the block is the longest line. A body whose every paragraph is centred is
placed as a block with the attribute off as well.

## What a stretched line widens

A wrapped line under `just`, `justLow`, `dist` or `thaiDist` gives its spare room to some of its gaps,
in equal shares. `dist` does so to a paragraph's last line too, and a line that a break closes is
stretched as any other. 50 of 50, and 17 of 17 for shaped text.

| gap                                                              | `just` | `justLow` | `dist` | `thaiDist` |
| ---------------------------------------------------------------- | ------ | --------- | ------ | ---------- |
| after a space or a no-break space                                | yes    | yes       | yes    | yes        |
| … in a shaped run                                                | yes    | no        | yes    | yes        |
| beside a character whose run is `ja`, `zh` or `ko` by `@lang`    | yes    | no        | yes    | no         |
| between any other two                                            | no     | no        | yes    | no         |
| after a character of a Thai run, tagged Thai by either attribute | no     | no        | no     | yes        |

- A **shaped run** holds a character of the complex scripts or a combining mark. Its letters are never
  parted, except under `thaiDist`. Nor is a character past the basic plane from its neighbours.
- The spaces a line closes with keep their width. A hanging mark lies outside the column, and the rest
  of the line fills it.
- With no gap to widen, a line is centred where its row ends and starts at the column where it wraps.
- Text with `wrap="none"` is never stretched.

The best rivals: any letter tagged Thai under `thaiDist` 49, a no-break space kept as it is 49, only
the gap after a tagged character 48, only between two of them 48, a lone word centred where it wraps
too 46. What the renderer did, spaces alone, fits 37 to 39.

## Turned and stacked lines

- **`eaVert` and `mongolianVert`.** The line is split in half, not by its face. An upright glyph is
  centred on that middle and a sideways run has its baseline half of `ascent − descent` below it, each
  by its own face and drawn size. Either is then raised **across** the line by its shift. A bullet is
  set the same way. 44 of 44; a glyph raised along the line fits 35, a bullet on the text's baseline
  34, sizes as asked 29, half the advance 18.
- **`wordArtVert` and `wordArtVertRtl`.** A column is its widest cell as drawn, the closing mark's
  included, times the line spacing. 22 of 22, against 14 with the spacing ignored, which is what ADR
  0040 shipped. It breaks by the word, and by the cell only inside a word too long for it: 16 of 16
  against 2.
- **Where lines stack from the left**, in `mongolianVert` and `wordArtVert`, a paragraph's space after
  comes first and its space before last. 16 of 16 against 8.

## Rules and highlights

**Underlined neighbours share one place**, whatever their faces, sizes, colours and kinds. Each run's
own rule would have an offset and a thickness, from its face and its size; the line's are the means of
those, weighed by the width each run covers. Each run then draws its own kind there in its own colour.

- A plain run parts its neighbours. So does a subscript, which has a rule of its own; a superscript
  moves nothing where level text shares its line's rule.
- **No underline leaves its run's own natural line.** One a face would put lower stops at the bottom
  of that line: the face's natural descent below a level baseline, half a natural line from the middle
  of a turned one, whatever the line spacing. Heavy and double rules are built round the kept place.
- A run is ruled at the size it asks for, small capitals included, or at the drawn size if shifted.
- The rule ends at the line's last visible character. `u="words"` does not stop at spaces.
- The spaces a line closes with weigh in the mean, unless the line is stretched or they are all of
  their run.
- In a turned line, or under superscripts alone, the deepest baseline's own rule serves for all.

| where a line's underlines lie                  | fits   |
| ---------------------------------------------- | ------ |
| **as above**                                   | 65/65  |
| … closing spaces weighed always, or never      | 64/65  |
| … small capitals at the size drawn             | 63/65  |
| … superscripts counted, or subscripts sharing  | 62, 60 |
| … a mean in turned lines too                   | 58/65  |
| … a place for each colour and kind             | 57/65  |
| … wherever the face puts it, past its own line | 55/65  |
| … kept in the whole line, once shared          | 54/65  |
| an even mean                                   | 55/65  |
| the first run's, or the largest's              | 47/65  |
| one a word                                     | 51/65  |
| one a run, as the renderer had it              | 36/65  |

**A highlight** covers one band for the whole line, however unlike its runs. It holds the box of every
face on the line, and the closing mark's, each hung from its natural descent, or in a turned line from
half its natural line. It does not rise with a shifted run. It covers the spaces a line wraps at and
not those before a break or a paragraph's end. 26 of 26; the line's own height fits none, and neither
does each run's own box.

**A stacked column** has rules of its own:

- **One underline runs down it**, off the left side of its leftmost glyph and not off its cell or its
  middle. Neighbours share its place as they do in level text, and superscripts count. It is kept
  within half its run's cell of the middle. 39 of 39, against 29 for a rule a run and 20 for one off
  the cell.
- **A strikethrough is a bar across each visible glyph**, at the size it is drawn. One line down the
  column fits 32.
- **A highlight is one band centred on the column**, as wide as its cells reach together with every
  glyph drawn from one left side: `max((cell + glyph) ÷ 2) + max((cell − glyph) ÷ 2)`, the closing
  mark counted as a space. 19 of 19, against 4 for the widest cell.

**The numbers are the font's own.** ADR 0034 measured eight faces and could not say where a
strikethrough's thickness comes from. It had compared Arial's 0.050 em with 150/2048, which is the
thickness of its underline; the strikethrough's is 102/2048. One deck then asked PowerPoint for both
rules in every one of the 263 faces installed here, beside the numbers Windows reports for each. The
strikethrough is at the font's own `OS/2` numbers in all 263, to 0.0032 em. The underline is not:

| faces                                       | the underline                                           |
| ------------------------------------------- | ------------------------------------------------------- |
| 248, four of them stopped at their own line | the font's own `post` offset and thickness              |
| MS Gothic's three, Malgun Gothic's two      | 0.100 em down and 0.050 thick, whatever the font says   |
| MingLiU's four, Microsoft JhengHei's four   | the font's thickness, at the bottom of the natural line |
| Ubuntu Mono's two                           | stopped 0.012 em above the bottom of its line           |

A double underline is two rules of half the thickness with a whole one between them, and it ends where
the single would. All 28 East Asian faces draw it lower and closer: it starts where the single would,
with half a thickness between. The renderers still draw eight faces' measured rules and Arial's for
every other. The rest is on 8.1's row, which will read the font.

## What the renderer had wrong

Every one of these was mine, and every one was in the released packages.

**Lines and blocks**

1. `a:br` did not end a line, and two in a row were one.
2. A block was anchored by the height of an untrimmed last line, and `@spcFirstLastPara` was ignored.
3. A baseline was right at single spacing only, and a line of several faces was divided by its largest
   run's.
4. A line's height followed the sizes asked for, not those drawn. Shifted small capitals were shrunk
   twice.
5. A size under `@fontScale` was not rounded to a whole point, and `@lnSpcReduction` multiplied the
   spacing where it is subtracted from it.
6. An empty paragraph skipped its space, drew a bullet, took a number, and was 18 pt where it had no
   mark of its own.
7. Percentage space was a percentage of the paragraph's largest size.

**Breaking**

8. The first line wrapped at the column less `@marL`, whatever its indent or bullet, and `@marR` was
   ignored.
9. Marks were held, and hung, in every language.
10. A line could end right before a space, or in an opening bracket with a space after it.
11. A soft hyphen was neither drawn nor paid for.
12. A deck's `@latinLnBrk` and `@hangingPunct` were ignored.

**Placing and stretching**

13. A bullet stayed at the margin under centred and right-aligned text.
14. A centred or right-aligned line ending in a mark sat half the mark, or all of it, too far right.
15. A body with `@anchorCtr`, or centred throughout, was placed by its column and not by its lines.
16. A justified line counted the space it closes with, and fell short of the edge by it.
17. `dist` widened only spaces, `just` left Japanese, Chinese and Korean ragged, and `thaiDist` parted
    only Thai words.
18. Text that does not wrap was stretched.
19. A no-break space was widened by the browser and not counted by the layout.

**Turned and stacked**

20. Vertical East Asian text was centred at single spacing only.
21. A sideways run after an upright one was drawn over it, from the start of the line.
22. A raised upright or stacked glyph moved along its line instead of across it.
23. A WordArt column ignored line spacing and empty paragraphs, took its cell at the size asked for,
    and broke by the cell where it should break by the word.
24. Paragraph space was on the wrong side where lines stack from the left.
25. A bullet of another size sat on the text's baseline, and an East Asian one lay on its side.

**Rules and highlights**

26. Each run had an underline of its own, with a step where a neighbour's face or size differed and a
    gap under the space between them.
27. `u="words"` skipped spaces, and small capitals were ruled at the size drawn.
28. A rule under a justified line kept its natural width.
29. An underline was drawn where its face puts it, even below its own line.
30. An underline or a strikethrough on upright or stacked glyphs threw.
31. A highlight was the line's whole box in the SVG, and the font's own box in the HTML layer.

**The browser**

32. Text below its `@kern` size was measured unkerned and drawn kerned.
33. A page's own text styles reached a slide inlined in it. In a right-to-left page every line was
    drawn its own length too far left.
34. In the HTML layer, small text, lines of several faces and large bullets sat on the wrong baseline,
    a wavy underline was straight, and a dot-dash was a dash.

A body is now set in steps, a file to each: `pieces.ts` says how characters are drawn, `align.ts`
shares out a line's room, `decoration.ts` places its rules and highlights, `lines.ts` breaks and
stacks, and `layout.ts` turns and anchors the block they make. A table needs the last two apart: a
row's height comes from the first and a cell's anchor from the second.

## The HTML layer

ADR 0034 said this layer's baselines were within one CSS pixel. I measured 1,920 mixtures of faces,
sizes and spacings in Chromium, and they were not:

| how a line is built                                                    | drift, CSS px    | over 1 px |
| ---------------------------------------------------------------------- | ---------------- | --------- |
| as released: the page's 16-px font on the line itself                  | up to 3.06 low   | 611       |
| `font-size: 0` on the line                                             | −1.35 to +0.36   | 91        |
| an empty box that holds the baseline, taller than any glyph on it      | −0.014 to +0.016 | 0         |
| **the same box, reaching a whole number of pixels above the baseline** | ±0.001           | 0         |

Chromium rounds a font's ascent to whole pixels before it lays a line out. The empty box is what the
line is laid out by, and everything beside it has `line-height: 0`, so no font's rounding reaches the
baseline, at any spacing and with a bullet of any size.

That is where a browser lays text out, and not yet where it paints it. **Text that `left` and `top`
place is painted on the nearest whole pixel, and so is anything transformed.** A glyph stood upright
was both, and came out nearly a point aside. A `transform` is not rounded, so blocks, lines, glyphs and
raised text are now all placed by one. I compared 166 pictures from the two renderers, at two pixels to
the point: 57 of them differed when `left` and `top` did the placing, and none does now, on Windows or
on Linux.

The layer draws its rules and highlights from the SVG's own nodes, so the two cannot differ. It drops
whatever text styles its page has. SVG has attributes for five of those, and the text's group states
them: direction, slant, weight, letter spacing and word spacing.

## The fidelity grids are packed

The corpus was at 16.0 of its 16 MiB. ADR 0064 left the cap as a decision for the owner, and none is
needed: 8.1 MB of it was PowerPoint's reduced grids, uncompressed. `.ppt.grids` is now version 2, six
bytes of header and one zlib stream. All 655 grids decode to the same values, 8,139,547 bytes became
802,615, and the corpus is 9.3 MiB. The reader refuses version 1.

## Verification

- **Tests from the fixture.** `packages/text/src/lines/baseline.test.ts` and
  `packages/text/src/runs/decoration.test.ts` replay the rows, the shared rules and the bands through
  the package's own functions. `packages/render-svg/src/text/lines.test.ts` lays out every one of the
  516 bodies and holds each string's start, each rule and each highlight to where PowerPoint drew it.
  Each group is counted, so a skipped body fails.
- **The browser's own pen.** A string can be right and still not be what is drawn. Chromium is asked
  where it puts each character of stretched, kerned, Thai and decomposed Hangul text, in the SVG and in
  the HTML layer, and that is held to the layout. Both renderers' pictures of lit and ruled text are
  compared pixel by pixel at two pixels to the point, level, turned and stacked, on Windows and Linux.
- **Mutants, 225 of 225 killed**: 61 in `text`, 121 in `render-svg`, 38 in `render-dom` and 5 in the
  grid packer. Eighteen survived a first run. Four of those stood text half a pixel aside, which the
  picture comparison then let pass. Thirteen were missing assertions: Thai marks and a sara am
  parted, `@latinLnBrk` and `@hangingPunct` unread, every segment wrapped as the first, a stacked band
  of the wrong width, a typeface's rules asked for where nothing is ruled, a rule under a coloured glyph,
  a run always kerned, and a page's font size. The last had changed nothing because the two styles it
  touched did nothing, and those are gone.
- **PowerPoint's own pixels.** `pnpm fidelity` compares 254 slides with PowerPoint's pictures of them.
  72 moved: 68 are closer to PowerPoint, none is further, and 4 score the same. The largest step is slide
  40 of `a46`, from 9,819 to 9,946 of 10,000, and the mean goes from 9,844 to 9,849. The builds on npm
  gave the scores before, and reproduced the recorded baseline exactly. Gate 3 moved at the same 19
  slides of `a46`, at each of its five widths. All four baselines are recorded again, Linux's two by CI
  run 51701259014, where the same 72 slides and the same 95 zoomed rasters moved as on Windows.
- **`pnpm check`** green before the commit that claims this.

## What I had wrong on the way

**In earlier records**, each now with a pointer to this one:

- ADR 0030: that a browser cannot supply the last line's numbers, and that the first line keeps to the
  frame's top under `@spcFirstLastPara`.
- ADR 0029: that marks are held and hung by script, and that a centred line must ignore a hanging one.
- ADR 0032: that `@anchorCtr` centres the widest line. It centres the block between the outermost
  edges of all of them.
- ADR 0034: that every baseline is the face's share of the advance, that the HTML layer was within a
  pixel of it, that `u="words"` skips spaces, and that a strikethrough's thickness is not the font's.
- ADRs 0039 and 0040: that a glyph is centred on half the advance and a column is as wide as its cell.
  Both hold at single spacing only.

**In this one**, before a probe or a test caught it:

- I gave neighbours of unlike colours or kinds a rule each. I drew an underline wherever its face puts
  it. I made a stacked highlight as wide as its widest cell.
- I took "PowerPoint draws each font's own numbers" from eight faces. The other 255 say it is true of
  most and not of any East Asian double rule.
- My first language probes tagged Japanese text `en-US`, which is the very thing they were to ask.
- PowerPoint keeps state after shaped text, so probes read after a Thai one came back changed. The
  shaped ones are now a deck of their own, read last.
- I turned kerning off with an SVG attribute that does nothing, and a test that compared strings passed.
  `font-kerning` works as a style only.
- The empty box that holds an HTML line was as tall as the line, and a bullet larger than the line sat
  3 pt low. The box is now taller than any glyph on the line.
- A comment of mine said a run is split by script when it is laid out. It is not; see the first open
  question.
- My mutant runner counted failures from files it had run earlier, and reported false kills.
- I had compared the renderers' pictures on Windows alone, at one pixel to the point, and let five
  pixels differ. Four bodies failed on Linux. I averaged that difference away before I asked where it
  came from, and it came from my own layer: `left` and `top`, as above. The comparison now lets nothing
  differ.

## Deviations from the plan

- **This is a change of its own**, ahead of the tables 4.4 is for. The plan has no row for it, because
  ADR 0028 to 0040 recorded the text engine as finished.
- **Exports changed in `text` and `render-svg`.** The changeset names them. There is no shim. The site's
  text demo, snippet and guide move with them, so `website.yml` is red until a release serves the new
  names, which is what ADR 0055 asks of it.
- **The corpus cap needed no decision.** 4.3 left it to the owner, and packing the grids answered it.

## Open questions

What the renderers do not draw yet:

1. **Every character is drawn in its run's `a:latin` typeface.** `splitScriptRuns` exists and neither
   renderer calls it, so `a:ea`, `a:cs` and `a:sym` are ignored. It is on the plan's list of carried
   work.
2. Rules of faces beyond the eight, and the East Asian double, as above. A bold face's own numbers are
   unmeasured.
3. The ellipsis of `vertOverflow="ellipsis"`, columns after the first, and tabs.
4. A deck's own `p:kinsoku` sets do not reach the renderer.
5. Kerning down a stacked column. PowerPoint pulls Arial's `W` and `a` 1.1 pt together at 40 pt.
6. Arabic under `justLow`, which PowerPoint stretches with kashidas, and the gap inside a Thai sara am,
   which it widens and CSS cannot.

What is not settled:

7. **Gabriola**, as above.
8. **The box is read at 1,000 px and rounded there**, so Courier New at exactly 106% falls on the wrong
   side of its threshold. A larger size would settle it and is tied to `font-metrics.json`.
9. Upright lines at exactly 200% spacing go either way by face.
10. Whether a line cut off by `vertOverflow` still counts in the edges `@anchorCtr` centres between. I
    count every line.
11. One sample each, so an anecdote and not a rule: halfwidth katakana tagged Japanese was not spread;
    closing no-break spaces are underlined and not lit; Latin beside Thai under `dist`.
12. Text beside a shaped run is set as shaped or not depending on what PowerPoint drew before it. The
    renderers set it as not.
13. Not asked: the hyphen of a small-capitals run, a word cut exactly at a soft hyphen whose hyphen does
    not fit, Thai not tagged Thai under `thaiDist`, whether PowerPoint parts decomposed Hangul, and
    which way up the full stop of an upright number stands.
14. A page's `text-transform`, `font-variant`, `font-stretch` and `writing-mode` still reach a slide
    inlined in it. The HTML layer resets them all.
