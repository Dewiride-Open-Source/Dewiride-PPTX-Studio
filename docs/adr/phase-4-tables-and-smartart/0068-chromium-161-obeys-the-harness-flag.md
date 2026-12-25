# 0068 — Chromium 161 obeys the harness's flag

Date: 2026-12-25
Status: **accepted** — Playwright 1.63.0 → 1.66.1 moves Chromium from 153.0.8010.12 to
161.0.8219.4. On Windows no slide is drawn differently at its own size. On Linux every line of text
moves by up to 0.065 pt, because a flag the fidelity harness has always passed did the opposite of
its name there until Chromium 160. The same update showed that the two tests of a browser's pen
allowed a distance that only happened to hold; they now state Chromium's layout arithmetic exactly.

**Maintenance during 4.4.** [0066](0066-node-26-and-a-clean-audit.md) left Playwright as the one
update of the test tools not taken, because it moves Chromium and every Chromium-keyed record with
it. This is that move, alone, as [0061](0061-chromium-153-draws-what-151-drew.md) was: no renderer
source changes here, so digest churn cannot hide a regression. Dependabot #85 proposed 1.64.0;
1.66.1 is the current release. Playwright's own release notes from 1.64.0 to 1.66.1 name no change
to fonts and none that breaks how this repository drives it.

## What moved

The procedure is 0061's: each file removed and written fresh, Windows on this machine and Linux by
the dispatch of `record the linux baselines`. **Since [0069](0069-no-run-is-red-by-design.md) that job is
`baselines.yml`.**

| record                        | entries | raster digests moved | SVG digests moved | other change    |
| ----------------------------- | ------- | -------------------- | ----------------- | --------------- |
| fidelity, `win32-x64`         | 254     | 0                    | 0                 | user agent      |
| fidelity, `linux-x64`         | 254     | 56                   | 252               | user agent      |
| Gate 3 zoom, `win32-x64`      | 500     | 3                    | 0                 | user agent      |
| Gate 3 zoom, `linux-x64`      | 500     | 207                  | 500               | user agent      |
| `font-metrics.json` (Windows) | —       | —                    | —                 | `chromium` only |

The environment each record names differs from the one it replaces in the `chromium` string alone:
on each platform the same faces are present and absent as before, with the same advances. The score against PowerPoint is
unchanged on Windows, where it is measured: corpus mean 9849 bp, noise floor 4 bp. The three zoom
slides that moved there are `a46-hundred-slides-37` at 3840 px (116 of 8.3 million pixels, by up to
3 levels of 255) and `-50` at 3840 (5 pixels, 1 level) and at 960 (36 pixels, 2 levels), all on the
antialiased edge of a curve.

## Why Linux moved

A probe on the CI runner asked both browsers for the box of the same faces, under the harness's own
flags. Every advance is the same. The box is as tall as it was; only where the baseline cuts it
differs:

| face, size                | Chromium 153 | Chromium 161 | Windows, both |
| ------------------------- | ------------ | ------------ | ------------- |
| Arial, 16 px              | 13 / 4       | 14 / 3       | 14 / 3        |
| Arial, 24 px              | 21 / 6       | 22 / 5       | 22 / 5        |
| Arial, 1000 px (measured) | 904 / 213    | 905 / 212    | 905 / 212     |

The cause is in Chromium's source at the two tags, and it is the harness's own flag.

- **The flag was inverted.** The harness launches Chromium with `--disable-font-subpixel-positioning`
  ([0035](../phase-3-text/0035-the-fidelity-harness.md)). At 153.0.8010.12,
  `ui/gfx/font_render_params_linux.cc` sets `subpixel_positioning` from the device scale factor only
  where the switch is absent. Chromium commit `fd8da843ba` (2026-11-18, "Make
  --disable-font-subpixel-positioning disable subpixel positioning") says what that did: "Since
  FontRenderParams::subpixel_positioning defaults to true and Fontconfig never sets it, the switch
  actually enabled subpixel positioning at 1x … the opposite of what its name says." GitHub's
  compare puts the commit in 160.0.8195.19 and 161.0.8219.4 and not in 159.0.8154.6.
- **The borrow is unchanged.** `FontMetrics::AscentDescentWithHacks` in Blink's
  `platform/fonts/font_metrics.cc` is the same at both tags: on Linux, under subpixel positioning,
  where the descent rounded down it takes a pixel for it from the ascent.

So under the harness 153 borrowed and 161 does not. The test jobs launch Chromium without the
switch, where subpixel positioning is off at one device pixel to the CSS pixel in both versions,
which is why [0052](../phase-3-text/0052-the-box-rounds-half-up-and-the-markup-names-its-face.md)
and [0053](../phase-3-text/0053-what-linux-and-macos-said.md) never saw the borrow while every
Linux baseline had it.

The renderer measures every face at 1000 px, so the borrowed pixel arrived in the markup as about a
thousandth of the type's size. That is the whole change, and it was checked slide by slide: a second
probe drew every corpus slide, and twelve of `a46`'s at four more widths, through both browsers.

- Of 302 pictures drawn, 300 differ in their markup and none in a horizontal position. The widest
  move is 0.065 pt.
- On 280 of the 300 only the `y` of text moved. The other twenty hold an underline, whose rule hangs
  from its baseline, or vertical text.
- **The markup 153 wrote, drawn by 161, is 153's picture to the pixel on all 302.** The rasteriser
  itself did not change, so all 78 pictures that moved did so because of the new baselines.

The two platforms agree more often for the same reason: 34 slides have one SVG digest on both, where
two had.

## A line is laid out in sixty-fourths

The first push failed `check` on Linux (run 51744559026) in two tests, one in each renderer, on the
same probe: the last piece of `stretched-turned`'s first line started 0.046875 pt right of where
the layout set it, and both tests allowed 1/24 pt.

**Why that line changed.** Its runs name `MS Gothic`, which the runner does not have. "ab" at 40 pt
in that family is 40.00 pt wide under 153 and 37.75 under 161: another face answers. The range
holds a change that does exactly this, Skia `4b89673b59` (2026-09-23, "[Fonts] Fix
SkFontConfigInterface_direct font match"): a family fontconfig does not rank first is no longer
returned as a stand-in of the same metrics, so the caller goes on to the next family it was given.
I read that commit and did not bisect it. On the runner the two browsers lay out 31 of the 397
probes with flowing text differently, all 31 name `MS Gothic`, and this line holds six flowing
pieces where it held five.

**Why the bound was wrong.** Chromium lays a line out in layout units of 1/64 px
(`using LayoutUnit = FixedPoint<6, int32_t>` in `platform/geometry/layout_unit.h`).

- A piece of text takes its width rounded up to one: `ShapeResult::SnappedWidth()` is
  `LayoutUnit::FromFloatCeil(width_)`.
- A length a page writes is cut toward zero: `MinimumValueForLength` returns
  `LayoutUnit(length.Pixels())`, whose constructor is a saturated cast.
- SVG text is laid out the same way at the size it is drawn at: `svg_text_layout_algorithm.cc`
  takes each item's inline size from that layout and divides by the scaling factor. There the unit
  is a sixty-fourth of a screen pixel, and a `dx` is not rounded at all.

Both renderers let the pieces of a line flow, so that a kern across a run boundary survives
([0034](../phase-3-text/0034-text-in-both-renderers.md)). Each piece therefore starts where the
last one ended, up to a unit late for each piece before it. 1/24 pt is 2.67 units: the fifth piece
of that line started 2.42 units late and the sixth 3.00.

**The measurement.** Every flowing piece of T15's bodies, in both renderers, on three browsers:
Windows with 161 on this machine, and the runner with 153 and with 161 (run 51745556150). Each
reading of how a width becomes units was scored against where the browser's pen was:

| a width is taken | Windows, 161 | Linux, 153  | Linux, 161  |
| ---------------- | ------------ | ----------- | ----------- |
| **up**           | **960/962**  | **962/962** | **961/961** |
| to the nearest   | 745          | 746         | 715         |
| down             | 272          | 260         | 231         |
| not at all       | 272          | 260         | 231         |

The two misses on Windows are two Thai lines, one distributed and one justified, each exactly 12800
units wide: the browser's own sum of single-precision advances came to a hair more, and took the
next unit. A width within single precision of a whole unit can come out either side, and the tests
say so.

In the HTML layer a gap between two pieces is a written `margin-left`:

| a written gap is taken | Windows, 161 | Linux, 153  | Linux, 161  |
| ---------------------- | ------------ | ----------- | ----------- |
| **toward zero**        | **960/962**  | **962/962** | **961/961** |
| up                     | 960          | 962         | 960         |
| to the nearest         | 958          | 960         | 958         |
| down                   | 957          | 959         | 957         |
| not at all             | 957          | 959         | 956         |

Only thirteen pieces follow a gap, and only the runner's 161 has one that is positive and not whole,
which is what separates toward zero from up. So the HTML test sets two gaps of its own, +10.26 and
−10.26 pt, which every one of the four other readings gets wrong on any platform.

**The tests.** `packages/render-svg/src/text/lines.test.ts` and
`packages/render-dom/src/text/layer.test.ts` no longer allow a distance. For each piece they assert
that it starts where the pen before it was left, plus the layout's gap as that renderer writes it;
that it is as wide as its width rounded up to a unit; and that it stands on its baseline. What is
left over is what three written decimals can move a number, 0.0005 pt, and single precision,
2⁻¹³ pt. The other readings are asserted wrong in the same files: each of the three for a width
gets more than a hundred pieces wrong, and each of the four for a gap at least one of the two set
gaps.

Ten mutants of the two emitters, each moving a gap, a start, a baseline, a rise or a spacing by
0.002 to 0.02 pt, all fail. Every one is smaller than the 1/24 pt the tests used to allow.

**What it costs a slide.** In Chromium a line of n flowing pieces ends up to n/64 px right of its
layout, of a screen pixel in the SVG and of a CSS pixel in the HTML layer. The longest line in the
tests is six pieces and three units.

## What I had wrong on the way

1. The first version of this record said 153 borrowed a pixel that 161 does not, and that
   `--font-render-hinting=none` turns subpixel positioning on. I had measured the effect and guessed
   the cause. Blink's borrow is unchanged, and the flag that mattered is the other one.
2. It said CI on the branch was green before CI had run. `check` then failed.
3. When the two tests failed I first widened their bound to fit, before knowing why. That edit was
   thrown away, and the section above is what replaced the bound.
4. I pushed five probe workflows to two throwaway branches to look at the runner, and two of them
   could not run: one named a deck the corpus does not have, one was not valid YAML. The branches
   are deleted, and what the others measured is cited above by run.

## What this answers in earlier records

- [0052](../phase-3-text/0052-the-box-rounds-half-up-and-the-markup-names-its-face.md), open
  question 3, the Linux borrow under subpixel positioning: it is real, the harness had it switched
  on, and Chromium still does it wherever subpixel positioning is on.
- [0035](../phase-3-text/0035-the-fidelity-harness.md), open question 2, whether the pinned flags
  matter on Linux: this one does, and until Chromium 160 it pinned the opposite of what it names.

## The runs that are not records

- **Real faces (Linux, release-required):** green on 161, 2922 of 2922 widths inside the tolerance
  and the face box 93/93.
- **Real faces (macOS, dispatch only, not required):** red, as on every dispatch since 2026-09-12.
  It stays what 0053 left open. **[0069](0069-no-run-is-red-by-design.md) removed the job.**

## Verification

- `pnpm check` green on this machine against the new win32 records: 118 test files, 4700 tests.
- `pnpm corpus`: 183 entries, no violations.
- The two pen tests: 677 of 677 on Windows, and the ten mutants above.
- Linux is the pull request's own CI, whose required checks gate the merge.

## Open questions

1. **A Linux display of more than one device pixel to the CSS pixel.** Subpixel positioning is on
   there, so Chromium still borrows, and since `b7e914346f` it keeps slight hinting too. The runner
   is 1x and measures neither. The renderer takes a face's box from the browser it draws in, so its
   layout follows; `packages/text`'s reader does not borrow and would differ by a thousandth of the
   type's size.
2. **The other four pinned flags** are still unverified on Linux.
3. **The runner does not lay out the lines Windows does.** Whatever face answers for one it lacks is
   fontconfig's and Skia's choice, and that choice moved here. The pen tests hold in any face,
   because the layout measures in the same browser, but a probe about `MS Gothic` is not about it
   there.
4. **A long line of many runs.** n/64 px is nothing for six pieces and half a pixel for thirty-two.
   A `dx` that took back what rounding added would be right for Chromium alone.
