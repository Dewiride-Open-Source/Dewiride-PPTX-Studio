---
'@pptx-studio/text': minor
'@pptx-studio/render-svg': minor
'@pptx-studio/render-dom': minor
---

Text sits where PowerPoint puts it at any line spacing and in any typeface, not only at single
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
