# 0073 — A table draws the style its file defines

Date: 2026-12-26
Status: **accepted** — `Slide.Export`, which took every picture of C8, draws a copy of the slide
that has neither the file's own table styles nor its embedded fonts. `Presentation.Export` draws
what the screen shows. Asked again with that, 96 packages turn ADR 0063's rule round: a table draws
the style its file defines under its GUID (11/11), a built-in's GUID included (7/7), and one of
PowerPoint's 74 where the file defines none (230/230). Any other table still draws a 1-pt black
grid. Four of the corpus's 255 reference pictures lacked a style or a font, and are taken again.

**Part of sub-phase 4.4.** ADR 0063 said that nothing a file defines changes how its tables are
drawn. The 74 definitions, their GUIDs and the black grid are as recorded there.

Code: `packages/model/src/{document,table}.ts`, `packages/model/src/{parse,resolve}/table.ts`,
`packages/render-svg/src/table/layout.ts`, `packages/validate/src/rules/{id,rules}.ts`,
`tools/ground-truth/model/tables/styles/`, `tools/ground-truth/render/fidelity/`,
`tools/fidelity/oracle.ts`. Fixtures: `corpus/ground-truth/table-styles.json` and
`corpus/ground-truth/render/fidelity/oracle.json`. Changeset:
`.changeset/a-table-is-drawn-and-edited.md`.

---

## The picture and the object model named two styles

A table in a style of its file's own came out of `Slide.Export` as a black grid, while `Table.Style`
named the file's style and `Cell.Shape.Fill` gave its colours. Every other way of getting the
picture agrees with the object model:

| the picture                                                     | a style the file defines |
| --------------------------------------------------------------- | ------------------------ |
| `Slide.Export`, `SlideRange.Export`                             | left out                 |
| `Presentation.Export`, `Shape.Export`, `SaveAs` PNG, EMF or PDF | drawn                    |
| the window on the screen                                        | drawn                    |

C8 had held its pictures to the object model for the 74 built-ins alone (325/325), where the two do
agree. Its analysis now holds them together for every cell it reads of every probe (571 of 571), and
throws where they name two styles. It also takes each table with `Slide.Export` beside: 41 of 79 are
the same, and 38 are without their file's style.

## C8, asked again

96 packages in the same three themes, on PowerPoint 16.0 build 20625. Each table is drawn at one
pixel to the point and compared, byte for byte, with a control that no file's style can reach: a
built-in no file defines, or direct borders and fills. 94 slides were exported twice and are the
same both times.

| question                                      | the rule                                      | fits     | the rivals                                                                                           |
| --------------------------------------------- | --------------------------------------------- | -------- | ---------------------------------------------------------------------------------------------------- |
| a GUID the file defines, none of the 74       | the file's definition                         | 11/11    | the list's `@def` 6, the grid 0, the first built-in 0, nothing 0                                     |
| the bands and end rows of such a style        | as a built-in's (ADR 0064)                    | 4/4      | its whole-table part alone 0, the built-in's 0, the grid 0                                           |
| a built-in's GUID the file redefines          | the file's definition                         | 7/7      | the built-in 0, the grid 0                                                                           |
| a built-in's GUID the file does not define    | the built-in                                  | 230/230  | the first built-in 5; nothing, `@def` and the grid 3 each                                            |
| how the file's list is searched               | by `@styleId`                                 | 1/1      | by `@styleName` 0                                                                                    |
| … in lower or mixed case                      | matched                                       | 5/5      | the grid 0                                                                                           |
| … where it has one GUID twice                 | the first                                     | 2/2      | the last 0, neither 0                                                                                |
| an inline `a:tableStyle`                      | joins the file's list, behind it              | 10/10    | all in reading order 9, always its own content 6, the list alone 1, by its `@styleId` among the 74 0 |
| where the list is                             | at the end of the presentation's relationship | 2/2      | at `ppt/tableStyles.xml` 0                                                                           |
| a GUID nothing defines, and no GUID           | the grid                                      | 11/11    | nothing, `@def`, the first built-in 0                                                                |
| the grid in the second and in the third theme | 1 pt and black                                | 2/2 each | No Style, Table Grid 0, the theme's `dk1` 0, its `tx1` 0                                             |

**An inline style is the whole file's.** A table on another slide that names its GUID is drawn by
it, on an earlier slide as well. PowerPoint moves it into the list on the next save (ADR 0063), so
the file says the same before and after.

**A list PowerPoint repairs is empty.** It repaired fifteen packages: eleven for the forms ADR 0063
lists, and four whose list is cut off, has no bytes, or has a shadow without a colour or a colour
`reddish`. Where the list was at fault, everything in it is gone, and a table that names one of its
styles draws the grid. The schema has nothing but `a:tblStyle` in the list, yet an `a:extLst` there,
or an element of another namespace, is no fault to PowerPoint: it opens the file and draws the
styles.

**A style with an empty `a:solidFill` has no picture.** The schema lets the colour out. PowerPoint
opens the file as written, and then draws nothing of the slide: the page of its PDF is empty, and
`Presentation.Export` and `Shape.Export` fail. So there is nothing to follow, and C8 has no probe of
it.

The gallery's 74 styles and the bytes PowerPoint writes for each are the same as on build 20326.

## The pictures the renderers are compared with

`corpus/ground-truth/render/fidelity/` had been taken with `Slide.Export` too. Both commands over
the corpus's 53 decks differ in the jitter of text and in four slides: slide 3 of `a20-tables`,
whose table has an inline style, and all of `a31-embedded-fonts`. Those two decks are taken again.

**The other 51 decks keep their pictures.** They are of build 20326, and this machine has 20625 now.
Taken again on it with `Presentation.Export`, 113 of the 255 slides are the same in every cell, and
none but those four is under 9,989 of 10,000 against its reference. Two exports of one session are
as far apart as that: 9,991 at the worst. So taking them all again would have moved 138 slides by
noise and buried whatever a change of ours did. The index names the build that drew each deck, and a
capture of some decks on another build is no longer refused.

## What follows

- **`Document.tableStyles` is the file's list**: the styles of the part the presentation relates to,
  then the inline ones, the first of a GUID counting. Every `Sheet` carries it, so whoever has a
  slide can draw its tables. This is what ADR 0063 had decided against.
- **`tableStyleOf(table, styles)`** looks there first, then among the 74, and is `null` for the
  grid.
- **A list that cannot be read is empty**, whichever reader finds the fault, and `Document.problems`
  says why, as `MODEL_TABLE_STYLES`. The rest of the file loads. That is what a repair leaves, and
  an empty `a:solidFill` is taken the same way.
- **`V032` warns where neither the file nor the 74 define a table's style.** It had warned of every
  style of a file's own.
- **`V012` passes over an `a:extLst` in the list of table styles.** It had called that fatal, and
  PowerPoint opens the file as written.
- **`V033` refuses a style with a colour of other than six hex digits, or with a shadow without a
  colour.** PowerPoint repairs both. A list that is cut off or has no bytes is among the `problems`
  of the report, as every part is that cannot be read.

## What this says about embedded fonts

ADR 0007 found that PowerPoint does not draw an uncompressed embedded font, and concluded that
exporting a deck with its fonts needs an encoder for MicroType Express. `a31-embedded-fonts` holds
such fonts, in an EOT of version 2.2 with no compression flag. `Slide.Export` draws a substitute,
and `Presentation.Export` draws the font.

The script that took that experiment's pictures was never committed, so the command it used is not
on record. Its pictures bear the names our `Slide.Export` scripts give. Which forms PowerPoint loads
is therefore open again, and is the first thing to measure in sub-phases 8.2 and 8.7. The plan's
rows say so.

## Open questions

1. **Which inline style counts where a slide, a layout and a master define one GUID.** C8's inline
   styles are all on slides. The model takes slides first, then layouts, then masters.
2. **Which forms of an embedded font PowerPoint loads**, above.
3. **A colour of a style that is no colour.** PowerPoint repairs a list with one. The model keeps a
   colour as the file has it, on a slide as in a style, and it is refused where it is drawn.

## Verification

- **Tests from the fixture.** `packages/model/src/table-styles.test.ts` loads every probe as a file,
  asks which style each table has, and holds the answer to the control PowerPoint's picture is the
  same as. Each rival's score is held below its row count. `packages/validate/src/validate.test.ts`
  holds `V032` to exactly the tables that name a style and that PowerPoint drew as its grid.
  `packages/render-svg/src/table/draw.test.ts` draws a probe in its file's style, and as the grid
  without it.
- **PowerPoint's own pixels.** The three slides of `a20-tables` come to 9,992, 9,975 and 9,989 of
  10,000. The third's old reference scores 9,731 against its new one.
- **Mutants.** 122 small changes of the code named above, one at a time: 121 are caught. The other
  takes an error that is no reader's own for one, and no file brings such an error.
