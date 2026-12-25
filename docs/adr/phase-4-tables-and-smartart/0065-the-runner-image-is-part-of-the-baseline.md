# 0065 — The runner image is part of the baseline

Date: 2026-12-24
Status: **accepted** — every workflow names its runner image by version, the environment lock reads
the arcs a machine paints as well as its fonts, and both Linux baselines are recorded on Ubuntu
26.04.

**Maintenance after 4.3 · answers open question 2 of
[0041](../phase-3-text/0041-what-the-harness-was-not-gating.md), which expected a runner image to
break the gate through its fonts. It broke it through the C library.**

## What was red

Every pull request that reached `pnpm fidelity` from 2 December on failed there, six runs, each
naming the same 21 slides: `FID_RENDER_CHANGED`. No renderer had changed. All six were Dependabot's,
and five of them touched nothing but workflow files or `website/package.json`.

`ubuntu-latest` moved from Ubuntu 24.04 to 26.04 between the last green run (42995049269, 11
November, image 20261101.360) and the first red one (46850859714, 2 December, image 20261122.9).
GitHub had announced it ([actions/runner-images#14748](https://github.com/actions/runner-images/issues/14748)).

## What moved, and what did not

Measured on both images from one commit (runs 51615352574 and 51616055395):

| candidate                    | reading                                                                              | verdict      |
| ---------------------------- | ------------------------------------------------------------------------------------ | ------------ |
| the markup                   | 254 of 254 SVG digests identical                                                     | ruled out    |
| the fonts                    | 100 glyphs in 28 faces, every one the same coverage and advance at 64 px             | ruled out    |
| the processor or the kernel  | both images on an EPYC 7763, 0 slides moved on 24.04 and 21 on 26.04                 | ruled out    |
| the user space               | 24.04's user space in a container on the 26.04 host gives the 24.04 digests again    | **it**       |
| within it, glibc 2.39 → 2.43 | `tanf` differs on 82 of 645 inputs, `atan2f` on 72 of 612; `sinf` and `cosf` on none | **the part** |

The container moves three slides of its own, on either host alike: `a10-rtl-cjk-01`, `-02` and
`a40-unicode-02`, whose CJK and astral characters fall back to whatever faces that image carries.

The 21 slides differ in 1,076 pixels, by up to 61 levels of 255, and every one is on the edge of a
rounded corner. Chromium turns an SVG `A` command into curves with `tanf` and `atan2f`. A last-place
difference there is far below a pixel, but the scan converter picks how finely to divide a curve from
its rounded control points, and a corner on that threshold is drawn with other segments. So few
shapes move: of 120 round rectangles one did, and of the same 120 written as cubic curves, none.

Emitting cubics instead of `A` would make the raster independent of the library. Refused: the arc is
what the preset says, it is shorter, and a corner that differs by part of a pixel's coverage between
two operating systems is not a defect in the slide.

## Decisions

**1. Runner images are named by version.** `ubuntu-26.04`, `windows-2025` and `macos-26`, in all four
workflows. An action was already pinned to a commit because a tag is mutable, and a `-latest` label is
the same thing. The last two are what `windows-latest` and `macos-latest` already gave.
`tools/release/gate.test.ts` holds every job in every workflow to it.

A named image still takes GitHub's weekly package updates. What it cannot do is change its
distribution release, and with it the C library's version.

**2. The environment lock reads the arcs.** The lock's claim is that a machine unlike the recorded one
stops rather than scores ([0035](../phase-3-text/0035-the-fidelity-harness.md)). It read the browser
and the fonts, so this change passed it and was reported as a render that had changed, which sent its
reader to the renderer. `tools/fidelity/raster/curves.ts` paints 1600 round rectangles, every corner
a different radius, and records the digest as `curvesSha256`. A machine that differs throws
`FID_CURVES_CHANGED` before a slide is compared.

The sheet was chosen by measuring three on both images (run 51617051352):

| cell   | shapes | moved between 24.04 and 26.04 |
| ------ | ------ | ----------------------------- |
| 60 px  | 1600   | **34**                        |
| 120 px | 400    | 8                             |
| 240 px | 100    | 7                             |

As written, it reads `cfeea03d…` on 24.04 and `a083c518…` on 26.04, twice each (run 51617781519), in
about a tenth of a second. Windows reads `a083c518…` as well.

The sheet reaches the page as a `data:` URL. Gate 3 lets a page make no request once it is offline,
and counts a `blob:` image as one.

**3. The baselines are recorded again**, by 0041's procedure: the files removed, the branch
dispatched, and the artifact committed. **([0069](0069-no-run-is-red-by-design.md) moves that dispatch to
`baselines.yml`.)**

| record                   | entries | raster digests moved | SVG digests moved | environment          |
| ------------------------ | ------- | -------------------- | ----------------- | -------------------- |
| fidelity, `win32-x64`    | 254     | 0                    | 0                 | gains `curvesSha256` |
| Gate 3 zoom, `win32-x64` | 500     | 0                    | 0                 | gains `curvesSha256` |
| fidelity, `linux-x64`    | 254     | 21                   | 0                 | gains `curvesSha256` |
| Gate 3 zoom, `linux-x64` | 500     | 2                    | 0                 | gains `curvesSha256` |

The 21 are the 21 above, and the 2 are `a46-hundred-slides-30` at 960 px and `-56` at 1920 px. Linux was
recorded by run 51619408536, which scores 9829 bp against PowerPoint, as before, and holds Gate 3. Its
`curvesSha256` is `a083c518…`, the one Windows has.

## The other red

Three more runs since September failed `Test` with "Test timed out in 15000ms", always
`draws every grid edge PowerPoint drew, pixel for pixel across it` in
`packages/model/src/table-cascade.test.ts`. I wrote it in 4.3 as one test over 385,000 grid edges. It
takes 4.4 s here and 9 to 16 s on a runner that shares its processors with the rest of the suite, so
it passed or failed by the runner it landed on.

It and the three beside it that walk every styled slide now run once per fixture file, six parts
each, with the count of what was checked asserted per part. The longest part is 1.1 s here. Nothing
is skipped and the timeout is unchanged.

## Verification

- `tools/fidelity/raster/fonts.test.ts` is new: the lock had no test of its own. Each thing it reads
  is refused by its own code, a baseline that never recorded the arcs is refused, and no shape of the
  sheet reaches into another's cell.
- Mutants, 8 of 8 killed: the arcs never compared; a baseline without them let through; changed arcs
  reported as a changed render; a missing face let through; one radius on every corner of the sheet;
  the sheet's shapes overlapping along a row, and down a column; a workflow back on a moving label. The
  first of the two overlaps survived until the test read each shape's size from the sheet instead of
  assuming it.
- `pnpm check` green here against the new win32 records, and CI green on the branch.

## Open questions

1. The next image is a deliberate change now, and nothing proposes it: no Dependabot ecosystem reads
   `runs-on`. GitHub announces a retirement months ahead, and a retired label fails loudly.
