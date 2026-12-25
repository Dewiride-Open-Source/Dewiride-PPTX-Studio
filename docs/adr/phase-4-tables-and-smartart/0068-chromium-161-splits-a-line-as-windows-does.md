# 0068 — Chromium 161 splits a line as Windows does

Date: 2026-12-25
Status: **accepted** — Playwright 1.63.0 → 1.66.1 moves Chromium from 153.0.8010.12 to
161.0.8219.4. On Windows no slide is drawn differently at its own size. On Linux every line of text
moves down by up to 0.065 pt, because Chromium 161 divides a face's box into ascent and descent
there as it always has on Windows.

**Maintenance during 4.4.** [0066](0066-node-26-and-a-clean-audit.md) left Playwright as the one
update of the test tools not taken, because it moves Chromium and every Chromium-keyed record with
it. This is that move, alone, as [0061](0061-chromium-153-draws-what-151-drew.md) was: no renderer
source changes here, so digest churn cannot hide a regression. Dependabot #85 proposed 1.64.0;
1.66.1 is the current release.

## What moved

The procedure is 0061's: each file removed and written fresh, Windows on this machine and Linux by
the dispatch of `record the linux baselines`.

| record                        | entries | raster digests moved | SVG digests moved | other change    |
| ----------------------------- | ------- | -------------------- | ----------------- | --------------- |
| fidelity, `win32-x64`         | 254     | 0                    | 0                 | user agent      |
| fidelity, `linux-x64`         | 254     | 56                   | 252               | user agent      |
| Gate 3 zoom, `win32-x64`      | 500     | 3                    | 0                 | user agent      |
| Gate 3 zoom, `linux-x64`      | 500     | 207                  | 500               | user agent      |
| `font-metrics.json` (Windows) | —       | —                    | —                 | `chromium` only |

The score against PowerPoint is unchanged on Windows, where it is measured: corpus mean 9849 bp,
noise floor 4 bp. The three zoom slides that moved there are `a46-hundred-slides-37` at 3840 px (116
of 8.3 million pixels, by up to 3 levels of 255) and `-50` at 3840 (5 pixels, 1 level) and at 960
(36 pixels, 2 levels), all on the antialiased edge of a curve.

## Why Linux moved

A probe on the CI runner asked both browsers for the box of the same faces, under the harness's own
flags. Every advance is the same. The box is as tall as it was; only where the baseline cuts it
differs:

| face, size                | Chromium 153 | Chromium 161 | Windows, both |
| ------------------------- | ------------ | ------------ | ------------- |
| Arial, 16 px              | 13 / 4       | 14 / 3       | 14 / 3        |
| Arial, 24 px              | 21 / 6       | 22 / 5       | 22 / 5        |
| Arial, 1000 px (measured) | 904 / 213    | 905 / 212    | 905 / 212     |

Where the descent rounded down, 153 on Linux borrowed a pixel for it from the ascent. It does so
only under subpixel positioning, which `--font-render-hinting=none` turns on, and the renderer
measures every face at 1000 px, so the borrowed pixel arrived in the markup as about a thousandth of
the type's size. That is the whole change, and it was checked slide by slide: a second probe drew every
corpus slide, and twelve of `a46`'s at four more widths, through both browsers.

- Of 302 pictures drawn, 300 differ in their markup and none in a horizontal position. The widest
  move is 0.065 pt.
- On 280 of the 300 only the `y` of text moved. The other twenty hold an underline, whose rule hangs
  from its baseline, or vertical text.
- **The markup 153 wrote, drawn by 161, is 153's picture to the pixel on all 302.** The rasteriser
  itself did not change, so all 78 pictures that moved did so because of the new baselines.

This closes open question 3 of
[0052](../phase-3-text/0052-the-box-rounds-half-up-and-the-markup-names-its-face.md), the Linux
borrow under subpixel positioning: it was real, and it is gone. `packages/text` reads a face's box by
rounding half up with no borrow, which was right for a Linux browser without subpixel positioning
([0053](../phase-3-text/0053-what-linux-and-macos-said.md), 94/94) and is now right for one with
it. The two platforms agree more often for the same reason: 34 slides have one SVG digest on both,
where two had.

## The runs that are not records

- **Real faces (Linux, release-required):** green on 161, 2922 of 2922 widths inside the tolerance
  and the face box 93/93.
- **Real faces (macOS, dispatch only, not required):** red, as on every dispatch since 2026-09-12.
  It stays what 0053 left open.

## Verification

- `pnpm check` green on this machine against the new win32 records.
- `pnpm corpus`: 183 entries, no violations.
- CI on the branch green, all five release-required jobs among them.

## Open questions

1. A Linux user on an older Chromium with subpixel positioning still sees the borrow in the text a
   page measures for itself. It is at most a thousandth of the type's size, and the browser's own to
   have.
