# @pptx-studio/text

## 0.3.0

### Minor Changes

- 9df3ab7: Text sits where PowerPoint puts it at any line spacing and in any typeface, not only at single
  spacing in the six faces that had been measured.

  What you will see in a rendered slide:

  - **Lines.** A line break ends its line. The first line wraps by its own indent or bullet, and `marR`
    narrows the column. Commas and full stops hang, and are kept from starting a line, only in text tagged
    Japanese or Chinese. A soft hyphen draws its hyphen.
  - **Blocks.** Empty paragraphs keep their space and take no bullet or number. `spcFirstLastPara` is
    honoured, and `anchorCtr` centres the whole block. A bullet stays beside centred and right-aligned
    text.
  - **Stretching.** `dist` spreads letters and not only spaces, `just` spreads Japanese, Chinese and Korean
    text, and `thaiDist` spreads Thai.
  - **Vertical text.** Bullets and glyphs are centred at every spacing, and a WordArt column follows its
    line spacing and breaks by the word.
  - **Rules and highlights.** Underlined neighbours share one place, no underline leaves its own line, and a
    highlight is one band as deep as every face on the line. Upright and stacked text can be underlined,
    struck and highlighted.

  `text`:

  - `lastLineHeight` and `baselineDrop` take the advance, the size and a face's box, and
    `ParagraphBox.metrics` is `box`. Any face's box from `createFaceBoxProbe` answers, so
    `faceLineMetrics`, `hasFaceLineMetrics`, `MEASURED_FACE_METRICS`, `APPROXIMATE_FACE_METRICS`,
    `FaceLineMetrics` and `baselineShare` are gone.
  - `wrapText` takes `measureHyphen(index)` in place of `hyphenWidthPt`, and optionally `firstWidthPt` and
    `holdsMarksAt`, which `breakOpportunities` takes too. Without it no mark is held or hung.
    `LineBox.measuredEnd` is `visibleEnd`, before the spaces a line closes with, and `hangs` says whether
    its last mark hangs.
  - `underlineRules` takes the runs that share a rule, as `RuledRun`s, in place of one size and one face,
    and `decoratedStretches` is gone. `uprightPen` and `stackedPen` take `centrePt`.
  - New: `sharedSplit`, `naturalDescent`, `CENTRED_SPLIT`, `centredDrop`, `paragraphSpace`, `holdsMarks`,
    `spreadsCharacters`, `isThai`, `highlightReach`, `columnHighlightReach` and `SOFT_HYPHEN`.

  `render-svg`:

  - `ResolvedParagraph` holds `segments`, one for each stretch between breaks, in place of `runs` and
    `endRun`, and has `marginRight`. `ResolvedRun` has `lang` and `altLang` and no `hardBreak`.
    `ResolvedFrame` has `spcFirstLastPara` and `lnSpcReduction` and no `fontScale`: sizes arrive scaled.
  - `TextLine` has `highlights` and `rules`, and its `bullet` is a list of pieces. `TextPiece` has
    `letterSpacingPt`, `wordSpacingPt` and `kerned`, and no `source`, `highlight` or `rules`. Every
    `strutPt` is gone, and so are `TextLine`'s `sizePt` and `wordSpacingPt`.
  - `highlightNodes` and `ruleNodes` hand over what is painted behind and over one line.
  - `RENDER_TEXT_UNSUPPORTED` is gone, because nothing throws it. So are `SHIFT_SIZE_RATIO`,
    `SMALL_CAPS_RATIO`, `alignOffset`, `capStretches`, `stretches`, `strutHeight` and `PieceRule`.

  `render-dom`: every baseline in the HTML layer is within 0.001 of a pixel of the layout's, where it had
  been up to 3 pixels low, and text is painted there and not on the nearest whole pixel. Blocks and lines
  are placed by `transform`, not by `left` and `top`. The page's own text styles no longer reach the
  layer.

### Patch Changes

- 51f0fcd: Built with tsdown 0.23.11. The code does the same and the types are the same; the internal chunks have new
  file names, and every declaration is exported where it is declared.

## 0.2.2

### Patch Changes

- b58dd19: Built with tsdown 0.23. The declarations take a new shape, and the API is unchanged.

  - Every value is exported where it is declared (`export declare function …`), not in a trailing
    `export { … }`.
  - The types are exported in one `export type { … }`.
  - The JavaScript is byte-for-byte what 0.22 emitted.
  - In geometry, opc, validate and xml, the source maps name fewer symbols.

## 0.2.1

### Patch Changes

- cbc60d4: Linear time on hostile input, and a command oracle that cannot be split by the path it is handed.

  - **opc:** `sourcePartNameForRels` scans a name once, where it used to backtrack quadratically on a
    name holding many `/_rels/` segments (CodeQL `js/polynomial-redos`).

    It now also maps a name containing U+2028 or U+2029, which `isRelationshipPartName` already
    accepted. Before, `PartStore.danglingRelationships()`, documented never to throw, threw on such a
    deck, and census threw with it.

  - **text:** `decoratedStretches` finds the end of the rule with one backward scan. A run of spaces
    followed by a glyph no longer costs quadratic time. As before, only U+0020 is dropped; a tab or a
    no-break space still carries the rule.
  - **render-svg:** the same fix for the rules a slide draws. One unwrapped line of 2¹⁷ spaces took
    19 seconds to lay out and now takes milliseconds.
  - **cli:** `bisect --oracle command` puts the candidate path in `PPTX_STUDIO_CANDIDATE` and replaces
    `{}` with a quoted reference to it: `"$PPTX_STUDIO_CANDIDATE"`, or `"%PPTX_STUDIO_CANDIDATE%"` under
    cmd.exe.

    A temporary directory whose name holds a space, `&`, `$` or `%` is no longer split or expanded by
    the shell. **Breaking:** `{}` arrives quoted, so a command that quoted it itself must stop doing
    so.

## 0.2.0

### Minor Changes

- 55f3073: `TextOptions.cssFamilyFor` decides what a run's `font-family` says.

  `renderSlide` wrote the run's own family, quoted, which is right for a renderer that measures and
  draws through the same name and wrong for one that measured elsewhere. The hook is called once per
  piece with the run's family, weight and style; it defaults to the quoted family, so a caller that
  passes nothing emits byte-identical markup. `fontStack` takes the face a run was drawn in as a
  second argument and leads with it, deduplicated as before.

## 0.1.1

### Patch Changes

- 76b505c: Published with a provenance attestation. The first release went out over a token rather than OIDC, and npm attests automatically only on the OIDC path, so the registry recorded no attestation and `npm audit signatures` could not verify these packages. Nothing else about them has changed.

## 0.1.0

### Minor Changes

- 7d905f4: First release.

  `@pptx-studio/render-svg` turns a slide into an SVG string, and `pptx-studio render`
  does it from the command line with no browser and no LibreOffice — text included,
  measured out of the font's own tables. The other nine packages are what those two
  are built on and are published because they have to be, not because their surface
  is settled.

  Everything here is pre-1.0 and the API will change. What will not change without a
  very good reason is what the writer does to a package it was not asked to edit: a
  part nobody touched is re-emitted byte for byte, across all 54 decks in the corpus.
