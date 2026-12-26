# 0070 — A table's borders are strokes of its grid

Date: 2026-12-26
Status: **accepted** — 560 tables and 137 edits of one cell put 64 questions to PowerPoint. One
reading answers every one of them exactly, and each of 166 rivals misses at least one probe. A row
grows to its text and a column to its margins. A border is one stroke along a line of the grid for
as long as its pen is written alike. The export weighs a pixel by eight samples across and four
down, which answers ADR 0064's open question. PowerPoint saves all 137 cells the site's editor
changed as it saves its own edits of them.

**The second half of sub-phase 4.4.** ADR 0064 says which fill, which line and which text properties
each cell has, and ADR 0067 how tall its text is. This measures where all of that goes, draws it,
and edits a cell. What a head looks like, and what a line is under one and inside its pen, is ADR
0071's for shapes and tables alike, and what a shadow or a glow of either is worked out of is ADR
0072's. How large a table's heads are is asked here.

Code: `packages/render-svg/src/table/`, `packages/render-svg/src/{layout,shape,paint}.ts`,
`packages/render-svg/src/text/{draw,layout}.ts`, `packages/render-dom/src/text/{blocks,layer}.ts`,
`packages/model/src/resolve/table.ts`, `packages/paint/src/fills/pattern-tiles.ts`,
`website/src/demos/editor/`, `tools/ground-truth/render/tables/`,
`tools/ground-truth/model/tables/edits/`, `tools/ground-truth/lib/{raster,emf}.ts`. Fixtures:
`corpus/ground-truth/table-layout.json`, `corpus/ground-truth/table-borders/`,
`corpus/ground-truth/table-pixels/` and `corpus/ground-truth/cell-edits.json`. Changeset:
`.changeset/a-table-is-drawn-and-edited.md`.

---

## Four experiments

| experiment | what it asks                                         | probes                | questions | what is read                                                           |
| ---------- | ---------------------------------------------------- | --------------------- | --------- | ---------------------------------------------------------------------- |
| C10        | how large a table is and where its text goes         | 127 tables            | 17        | every cell's box from the object model, every line of text from an EMF |
| C11        | where its lines start and end, and what is over what | 149 tables            | 17        | every figure an EMF holds, corner for corner, in the order painted     |
| C12        | which pixels it takes                                | 284 tables and shapes | 17        | every pixel of a PNG at 960, 1280, 1920, 2560 and 3840 wide            |
| C14        | what an edit of one cell writes                      | 137 edits             | 13        | the cell's markup, saved before and after                              |

PowerPoint 16.0 build 20625, every deck read twice. A question is scored with every other rule at
its winner, and an analysis throws unless the winner fits every probe and each rival misses one.
C10's text is Courier New, so where a line of it belongs is arithmetic and not a measurement of
ours.

## Rows, columns and text (C10)

| question                                                 | the rule                                                        | fits  | the rivals                                                                                                     |
| -------------------------------------------------------- | --------------------------------------------------------------- | ----- | -------------------------------------------------------------------------------------------------------------- |
| how tall a row is                                        | its tallest cell's text and margins, never under `a:tr/@h`      | 17/17 | the text without its margins 2, `@h` 1                                                                         |
| the last line of a cell                                  | trimmed, as a text box's is (ADR 0067)                          | 9/9   | whole 1                                                                                                        |
| space before the first paragraph and after the last      | dropped                                                         | 5/5   | one of the two kept 2, both 0                                                                                  |
| what a cell spanning rows still lacks                    | goes to the last of them                                        | 9/9   | the first 1, evenly 1, by their heights 1, nowhere 1                                                           |
| … and when                                               | as each row closes, from the top                                | 5/5   | after all of them, a cell at a time 3                                                                          |
| how narrow a column can be                               | 2 pt and the side margins of the cells that start and end in it | 9/9   | the margins as seen in a right-to-left table 8, nothing inside a span 8, four ways to share a span's margins 2 |
| the cell's own `a:bodyPr`                                | ignored                                                         | 12/12 | honoured 5                                                                                                     |
| `anchor="just"` and `"dist"`                             | at the bottom                                                   | 6/6   | the top 4, the middle 4                                                                                        |
| `@anchorCtr`                                             | honoured                                                        | 3/3   | ignored 0                                                                                                      |
| vertical text                                            | never makes a row taller                                        | 11/11 | as tall as its longest unbroken line 3                                                                         |
| margins and alignment in a right-to-left table           | left is left                                                    | 8/8   | margins mirrored 1 of 3; alignment by the table 2 of 5, by the paragraph 1                                     |
| the frame's turn, mirrors and size                       | ignored                                                         | 6/6   | applied 1                                                                                                      |
| a frame wider or narrower than its table                 | keeps the left edge, and the right one of a right-to-left table | 5/5   | the left 2                                                                                                     |
| in a scaled or a turned group                            | upright, at its own size, its corner where the group puts it    | 12/12 | its middle 7, scaled 3                                                                                         |
| a word longer than its cell                              | breaks between characters, whatever `@horzOverflow` says        | 5/5   | as `@horzOverflow` says 4, runs over 0                                                                         |
| a cell with no `a:txBody`, and a position with no `a:tc` | one empty line of 18 points                                     | 5/5   | its margins 1, nothing 1                                                                                       |

A cell's text is a text box's in everything else, which ADR 0067 found of its lines.

**A row that ends too soon ends its spans too.** ADR 0056 asked no table whose `gridSpan` reaches
past the last cell its own row writes, and we ran it on to the edge of the grid. Thirteen more
tables in C7 say it stops at that cell, and that a `rowSpan` goes down past rows that end before its
column: 89 of 89, against 81 for our old reading.

## Lines (C11)

**A border is a stroke of a grid line, not the edge of a cell.** ADR 0064 gives each edge of the
grid its pen. Neighbouring edges are one stroke where the two pens are _written_ alike: one that
says `cap="flat"` beside one that leaves it out starts another, though they look the same.

| question                                   | the rule                                                                             | fits  | the rivals                                                                                                               |
| ------------------------------------------ | ------------------------------------------------------------------------------------ | ----- | ------------------------------------------------------------------------------------------------------------------------ |
| what one stroke is                         | neighbours written alike                                                             | 19/19 | the whole line 13, neighbours that look alike 12, each edge 0                                                            |
| how far it runs past where it stops        | half the widest line crossing there                                                  | 15/15 | half the narrowest 10, half the one before 6, not at all 2, half its own 1                                               |
| where two widths meet in one line          | the wider runs on and the narrower is cut back                                       | 14/14 | both stop at the grid point 2, both run on 2                                                                             |
| caps of dashes and of several rails        | a round one is half a disc of the whole pen on each dash; a square one is the line's | 17/17 | each rail its own 15, the line's ends alone 12, on a dash that ends there 9, on every dash 5, that dash longer 2, none 0 |
| the side a compound pen's first rail is on | the left of the way the line runs, which is right or down                            | 7/7   | right, outside, above or left, a single rail 0                                                                           |
| a pen that states no `@w`, and `w="0"`     | 0.75 pt, and a hairline no crossing line lengthens                                   | 5/5   | 1 pt 4, lengthened 4, nothing 3, the default 3                                                                           |
| arrowheads and `algn="in"`                 | honoured, and the line stops inside a head (ADR 0071)                                | 9/9   | dashed from its own start 8, a whole line under them 5, inset to the left 4, ignored 0                                   |
| what an inset pen's parts are counted in   | twice its width                                                                      | 15/15 | rounds over its band 13, over all of it always 12, only its heads 3, its own width 1                                     |
| where a diagonal ends                      | at the corners of the grid, under the borders                                        | 6/6   | inside them 3                                                                                                            |
| how a rising one is drawn                  | the falling one mirrored, rails and all                                              | 4/4   | upwards 2, downwards 1                                                                                                   |
| where a diagonal starts                    | at the side its row starts on                                                        | 6/6   | at the left 0                                                                                                            |

**What is painted over what**: the background, the fills, the inner verticals, the inner
horizontals, the two sides, the top, the bottom, the diagonals, then every border that has a
gradient or a pattern, then the text.

| question                             | fits | the rivals                                                                                 |
| ------------------------------------ | ---- | ------------------------------------------------------------------------------------------ |
| the order of plain lines             | 4/4  | diagonals first 3; verticals last, the outline first, cell by cell, the text first 0       |
| borders with a gradient or a pattern | 8/8  | after the borders and under the diagonals 7, in their place 3                              |
| what a gradient on one is laid over  | 5/5  | what is painted, against each edge of the grid 4 and the table 2                           |
| what the gradient's angle is from    | 6/6  | the slide's right, against the way the line runs 3                                         |
| what a table's shadow is of          | 5/5  | all that is painted but the text, against the fills 2, the background 1 and the text too 0 |
| the order of the cells' texts        | 4/4  | row by row, the right one first; the last column first 3, as written 1, by columns 0       |

Three things about an EMF cost a reading each. A figure inside a path bracket paints nothing: it is
a clip. Round-capped dashes are filled paths. A gradient is strips, and a clip lets them run a unit
past the figure they fill.

## Pixels (C12)

**A pixel is weighed by eight samples across and four down, counted from its corner** (12/12). The
same samples from the middle of their cells fit 0, its area 0 and its centre 0. That answers ADR
0064's open question. A double line of 4 points has a rail of 5⅓ pixels at 3840 wide, and what
covers a third of a pixel covers three samples of eight across and two of four down: 0.375 and 0.5.

| question                                    | the rule                                                                                      | fits  | the rivals                                                                                                 |
| ------------------------------------------- | --------------------------------------------------------------------------------------------- | ----- | ---------------------------------------------------------------------------------------------------------- |
| where a line's corner is kept               | the nearest 1/256 of a pixel, then the sixteenth at or past it                                | 52/52 | 1/512 first 31, the sixteenth alone 21, 1/128 first 20, 1/256 alone 14                                     |
| … and a fill's                              | the nearest sixteenth                                                                         | 12/12 | 1/32 7, an eighth 7, a line's corner 5, as written 5                                                       |
| which pixels a fill takes                   | those whose centre it covers, the first edge in and the last out                              | 6/6   | the reverse 1, all it touches 0, a share of each 0                                                         |
| up to what width a border is one pixel wide | a pixel and a half                                                                            | 23/23 | less than that 21, one pixel 11, less than two 10, none 9                                                  |
| … and which borders                         | those of one colour with neither dashes nor heads, whatever the rails                         | 67/67 | gradients and patterns too 65, dashed ones too 63, of one rail only 63, with heads too 47                  |
| a border with heads or dashes               | is as wide as it is written, but one pixel up to a unit, which its dashes are then counted in | 73/73 | one pixel up to an eighth of a point 71, dashes counted in its own width 67, one pixel only at no width 56 |
| what a border's heads are sized from        | its pen as it is written, a filled one from two units at least                                | 73/73 | an open arrow from two units too 70, both from the pen alone 53, from two points 35, as a shape's 26       |
| how those end                               | in a point half a pixel long, whatever the cap                                                | 12/12 | flat, square, as the cap says 3                                                                            |
| an inset pen that thin                      | counts as twice its width                                                                     | 28/28 | below a pixel only 26, as its own width 21, moved to the side 21                                           |
| what an inset pen's round cap covers        | one rail by itself, several together over the double pen                                      | 28/28 | always its band 25, always the double pen 25, its own width 17                                             |
| where a diagonal lies                       | its ends whole pixels from the table's corner, an odd pen half a pixel on                     | 40/40 | not that half 5; from the slide, on the grid, as a border 0                                                |
| a diagonal one pixel wide                   | what a square on its corner sweeps                                                            | 40/40 | with its cap 38, dashed ones too 35, a band down or across 27                                              |
| how far a diagonal's square cap goes        | half its pen as drawn                                                                         | 40/40 | half as written 37, nothing 35                                                                             |
| a line with a gradient or a pattern         | lies as a diagonal does, as wide as it is written                                             | 34/34 | in whole pixels 14, not the half pixel 7, three other places 4                                             |
| … with an inset pen                         | counts its dashes in half its width and has no square cap                                     | 28/28 | capped 26, in its own width 22, as any other 21                                                            |
| where a pattern starts                      | at the slide's corner, whatever it fills                                                      | 14/14 | at what it fills, at its table or group, or turned with it 0                                               |

So a border is antialiased where it lies, a diagonal is a line of a shape, and a line with a
gradient or a pattern is one too and is not drawn at all where it has no width. Patterns are one
unmoved grid over the slide for cells, shapes, turned and mirrored shapes, groups and lines. C3 had
read its 54 tiles at each shape's corner; the table of them now starts at the slide's.

**The heads of a table's lines are sized in three ways.**

- **A border's are sized from its pen as it is written,** or from twice that where it is inset. They
  grow with the picture and not by whole pixels, and the border under them is a third of a pixel
  wide where its pen is. PowerPoint counts its thinnest pens in a unit of 2²⁴ ten-thousandths of an
  EMU, which is 1677.7216 EMU or 0.132 pt. A filled head is drawn from two of them at least, and an
  open arrow from its pen whatever that is, so `w="0"` has none. A border of a unit or less with
  heads or dashes is one pixel wide at every scale. It stops for a filled head as a pen of one unit
  does, and of an inset one the heads alone are drawn.
- **A line with a gradient or a pattern** has a shape's heads for the width it is written: from two
  points up.
- **A diagonal** has a shape's for its whole pixels. Where it is one pixel wide and a pixel is less
  than two units, which is from 3,634 pixels to the slide's width, a filled head is larger by as
  much, and the line stops where it did. Ordinary lines of 0.15 and 0.25 pt do the same at 3840 and
  at 5120, level, upright and slanted, and those of 0.5 pt, two pixels wide there, do not. Those
  nine lines are in no fixture.

The borders with heads fit at 2880, 3200, 3520, 4320 and 5120 wide as well.

**Near the turn PowerPoint's arithmetic shows.** A corner that lies within eight single-precision
steps of where its rounding turns is kept one way or the other by the last bit. 187 of the 284
probes' pictures have one. Each is scored both ways and left out of the fixture; 25 of them keep a
corner on the other side than exact arithmetic does.

## How a browser is brought to the same pixels

A browser weighs a pixel by its area and PowerPoint by its samples. A sample stands for the cell
right of it and below it. So a figure drawn round the cells of the samples it covers comes to the
same share: a level or an upright edge goes before the first sample at or past it, and a slanted one
half a cell on, a head's corners with it. A fill is a rectangle of whole pixels, so neighbours share
an edge and leave no seam. A line and each of its heads are nodes of their own, where PowerPoint
fills them as one figure: a pixel that both cover in part differs by up to 51 greys of 255.

That is done at a scale somebody has named, as ADR 0054 has it: a mount or a `renderSlide` with a
width. Without one a table is drawn where it lies, at the widths it is written.

A table needs its text to know its rows. `layoutSheet` and `layoutSlide` take the text engine for
that, or `null`, which leaves the rows at `@h` and the cells without text. What it costs grows with
the cells: 2,000 rows of 8 take 211 ms, and 14,400 cells merged into one 16 ms. The HTML text layer
has an element to each cell, in the order the cells are read. That is not the order they are painted
in, so where the texts of two cells overlap the later one is on top there.

## Editing a cell (C14)

An editor's answer is markup, so the question is asked in markup: 137 tables, one edit of one cell
of each made in PowerPoint, and the file saved before and after.

| question                                   | the rule                                                                  | fits  | the rivals                                                  |
| ------------------------------------------ | ------------------------------------------------------------------------- | ----- | ----------------------------------------------------------- |
| text typed over a selection                | takes the look of the first character replaced                            | 13/13 | the character before it 11, the first run's 9, the last's 5 |
| text typed at a caret                      | takes that of the character before it, or after it at a paragraph's start | 13/13 | always after it 8, the paragraph mark's 4                   |
| a paragraph's mark                         | is a character like the rest                                              | 8/8   | keeps its paragraph's look 4                                |
| paragraphs joined                          | keep the first one's properties, unless whole paragraphs went             | 11/11 | always the first's 8, the last's 3                          |
| a line with no text                        | has no run: its look is its mark's                                        | 10/10 | the mark as it was 6, an empty run 3                        |
| a blank line that says nothing of its look | has the whole look of the mark before it                                  | 22/22 | its own run's 20, none 5                                    |
| a run with no text                         | says nothing of its paragraph's look                                      | 9/9   | it is the look 0                                            |
| what is typed beside a link                | is in it while more of the link follows, or nothing does                  | 20/20 | only where all of it is replaced 16, always 15              |
| a new fill                                 | replaces whatever there was and keeps how clear it was                    | 9/9   | opaque 7                                                    |
| a colour for the text                      | is written into every run, break, field and mark                          | 7/7   | the runs alone, all but the marks 0                         |
| an edit at a position a merge covers       | lands in the merged cell                                                  | 4/4   | in its own 1                                                |
| a cell with no `a:txBody`, a short row     | has a blank one written, and the rest of its row                          | 4/4   | refuses 0                                                   |
| what completes a row that ends early       | a cell to a column, merged where a cell above reaches down over it        | 7/7   | a span that ran past the row left as it was 4, plain ones 3 |

**The site's editor does the same.** A click picks a cell, a double click or typing opens its text
where it is drawn, Tab goes on to the next one, and the toolbar colours its fill and its text. An
edit is planned against the cell's own `a:tc` by what plans it for a shape, and what is typed is
compared with what was there, so the runs nobody touched keep their markup. Undo gives back the
file's own bytes.

It is held to C14 from both sides. The replay makes all 137 edits and compares the markup, then
types a thousand random edits into random cells and checks the rules on each. And the 137 cells as
our editor leaves them were opened in PowerPoint and saved: no repair, and each table holds what it
holds after PowerPoint's own edit, 137 of 137.

**Three things the editor answers for itself**, because a file has no answer to them.

- **Typing taken back by the browser** goes back through the session's own changes and not as new
  typing. The runs a person wrote over come back as the file had them.
- **A move is a step in the shape's own coordinates**, given again as the whole of the drag. So a
  shape in a group that is scaled, turned or mirrored stays under the pointer.
- **Two shapes with one `@id`** are told apart in memory only. PowerPoint opens such a file, and the
  file keeps them as they are.

## Found on the way

- **A flag has four spellings and no fifth.** PowerPoint opens `1`, `true`, `0` and `false`. It
  refuses `on`, `off`, `t`, `f`, `TRUE`, `yes`, an empty one, one with spaces, `2` and `-1`: 90
  files of one flag each. The model read some of those as true. One reader has every flag now, and
  throws `MODEL_FLAG`.
- **A hidden member of a group** is not drawn, and the rectangle its group's fill is laid over does
  not count it (two more probes in C6, 48 of 48 placed). We drew neither rightly.

## Open questions

1. **The last bit near a turn.** 25 pictures keep a corner on the other side, by a sixteenth of a
   pixel. Which order PowerPoint adds in would say, and nothing measured does.
2. **An inset gradient line under a round cap.** PowerPoint draws it with a wedge cut out of half
   its band from end to end and a quarter of a disc on one end. No probe asks it, and we draw the
   band whole and flat.
3. **Round-capped dashes on a border** are the browser's own dashes, so their half discs lie up to
   3/16 of a pixel from PowerPoint's: 24 greys of 255 at most on the pictures measured.
4. **Four things PowerPoint does with the thinnest pens, and we do not.** No probe holds one.
   - An inset pen of 0.05 pt with heads, and a double one of 0.1 pt with heads, each leave a black
     block on the picture outside their table.
   - At `w="0"` an open arrow leaves a speck under a pixel wide at each end of its line.
   - An open arrow on a slanted line under two points stops its line one or two thousandths of a
     pixel nearer its tip than on a wider one (ADR 0071): one sample of 32 along one side.
   - At 7680 pixels wide, where a pixel is less than a unit, the least head is smaller than two
     units.
5. **`a:cell3D`.** A cell's bevel is parsed and not drawn.
6. **Rows and columns.** The editor changes what a table holds and not its grid: nothing adds,
   removes or resizes a row or a column, or merges cells.

## Verification

- **Tests from the fixtures.** The tests beside `packages/render-svg/src/table/` lay out and paint
  each of the 560 tables again from its markup: C10's cells and lines of text where PowerPoint has
  them, C11's figures corner for corner and in its order, and C12's pictures pixel for pixel.
  Weighed by the export's samples those are two greys of 255 off at most at all five widths, but for
  round-capped dashes (question 3). In Chromium every edge of them is as dark as in PowerPoint's
  picture: to two greys where the line has no dashes, and to half a sample for each end of a dash
  that a pixel holds. `packages/render-dom/src/text/blocks.test.ts` holds the HTML layer's blocks to
  C10's cells.
- **Edits.** `tools/ground-truth/model/tables/edits/replay.test.ts` makes C14's 137 edits with the
  editor's own code and compares the markup, and `verify-edits.ts` beside it compares what
  PowerPoint saved of our 137 cells.
- **The editor on screen.** A script that is not in the repository walked it in Chromium: picking,
  typing, Tab, undo, pasting, dragging and the file it hands over. A text stays open while another
  window has the keys, and an undo right after Tab is of the cell that was left. The tests here open
  no page of the site.
- **PowerPoint's own pixels.** Of the 254 slides `pnpm fidelity` compares, this and ADRs 0071 to
  0073 moved 38: 23 are closer to PowerPoint, none is further, and 15 score the same. The mean goes
  from 9,849 to 9,869 of 10,000. The slides that hold a table:

  | slide        | before | after |
  | ------------ | ------ | ----- |
  | b04-table-1  | 7,654  | 9,923 |
  | a20-tables-1 | 9,140  | 9,992 |
  | a20-tables-2 | 9,640  | 9,975 |
  | a20-tables-3 | 9,109  | 9,989 |

  The last is held to another picture than it was before (ADR 0073).

- **Gate 3.** No slide of `a46` has other markup at another zoom, or on a 2x display, than the mask
  allows. 130 of its 500 pictures moved.
- **Baselines.** All four files are recorded again. Windows's are from here, with the reason and the
  count of pictures stated to `--record` each time: 36 and 130 for tables and lines, 15 and 65 for
  effects, and one for the table of ADR 0073. Linux's are from the `baselines` runs 51886129188,
  51932447498 and 51939343128. That workflow's first run, on `main` with nothing to record,
  was 51799117391.
- **Mutants.** 370 small changes of the code of tables and of what else this record touched, one at
  a time: 353 are caught. The other 17 change nothing that shows. Seven are values nothing reads in
  a cell's text frame, seven say the same another way, two are one EMU or a slack of a millionth,
  and one saves work. Of 1,060 changes of the editor, its own tests and the replay of PowerPoint's
  137 edits catch 1,026. The other 34 change nothing that shows. Twelve say the same another way,
  eleven are guards nothing meets, four are one EMU, three are values nothing reads, three save work
  and one moves an exact limit.
- **`pnpm check`** green before the commit that claims the sub-phase.

## What the release said

Pull request #105 merged as `5ce4d0f` on CI run 51963541544 with every check green, and main's own
run 51964275025 and CodeQL 51964274231 green on the merge. The canary before, 51950399187, was green
against the previous release. Release run 51964868572 published `@pptx-studio/model` 0.6.0,
`@pptx-studio/paint` 0.5.0, `@pptx-studio/render-dom` 0.5.0, `@pptx-studio/render-svg` 0.8.0,
`@pptx-studio/cli` 0.4.6 and `@pptx-studio/validate` 0.5.2 in 3 min 52 s, version commit `93407e9`.
The deploy that followed, 51965345257, waited 2 min 7 s for the registry and was live 4 min 35 s
after it started. The site's status page shows 4.4 done, and its package pages list
`parseTableStyleList`, `lineHead`, `tableCellAt` and `layerBlocksOf`. The canary after, 51965701658,
installed the twelve packages from npm, found every signature and attestation good, and was green.

The script that had walked the editor before the merge walked the live one, with the same result at
every step. It typed in and coloured the tables of `b04-table` and `a20-tables`, and PowerPoint
opened both downloads as they are, with every typed cell in its place.

Three things seen there are older than this record, and `docs/plan/phases.json` carries them: a deck
with a linked picture does not load, a font the computer lacks is drawn in the browser's serif, and
five faults of the editor.

## Deviations from the plan

- **Five records for one sub-phase.** ADR 0067 came first, because a row is as tall as its text. ADR
  0071 is of every line and ADR 0072 of every effect, not a table's alone, and ADR 0073 corrects
  which style a table has.
- **Shapes moved too.** The plan says tables. A border's heads, dashes and inset pen are any line's,
  and a table goes under effects as a shape does. So every shape's lines and effects are drawn by
  the same rules, and every pattern fill starts at the slide's corner.
- **Exports changed** in `model`, `paint`, `render-svg` and `render-dom`, with no shim. The three
  changesets name each.
