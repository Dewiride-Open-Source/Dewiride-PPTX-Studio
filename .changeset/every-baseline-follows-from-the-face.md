---
'@pptx-studio/text': minor
'@pptx-studio/render-svg': minor
'@pptx-studio/render-dom': minor
---

Text sits where PowerPoint puts it at any line spacing and in any typeface, not only at single
spacing in the six faces that had been measured.

What you will see in a rendered slide: a line break ends its line; the first line wraps by its own
indent or bullet; `marR` narrows the column; a bullet stays beside centred and right-aligned text;
empty paragraphs keep their space and take no bullet or number; `spcFirstLastPara` is honoured; and
in vertical text, bullets and glyphs are centred at every spacing. In the HTML layer every baseline
is within a 64th of a pixel of the SVG's.

`text`: `lastLineHeight` and `baselineDrop` take the advance, the size and a `FaceBox`;
`ParagraphBox.metrics` is `box`; `uprightPen` and `stackedPen` take `centrePt`; and `wrapText` takes
an optional `firstWidthPt`. `sharedSplit`, `CENTRED_SPLIT`, `naturalDescent` and `paragraphSpace` are
new. `faceLineMetrics`, `hasFaceLineMetrics`, `MEASURED_FACE_METRICS`, `APPROXIMATE_FACE_METRICS` and
`baselineShare` are gone: any face's box from `createFaceBoxProbe` answers.

`render-svg`: `setText` sets a body's lines without placing them, and `resolveSource` resolves any body
whose frame is known. `ResolvedParagraph` holds `segments`, one for each stretch between breaks, in
place of `runs` and `endRun`, and `marginRight`. `ResolvedFrame` has `spcFirstLastPara` and the file's own
`lnSpcReduction`, and sizes arrive already scaled. `TextLine.bullet` is a list of pieces, and
`strutHeight` and every `strutPt` are gone.
