/**
 * Autofit: what `a:normAutofit` and `a:spAutoFit` mean, measured in T4 by making PowerPoint compute
 * one and reading what it wrote. `corpus/ground-truth/autofit.json`, ADR 0030.
 *
 * Viewing applies a stored scale as written; editing walks `AUTOFIT_LADDER` for the first fit.
 */

import { TextError } from '../errors.js';
import { lastLineHeight, type BaselineSplit } from './baseline.js';
import { NATURAL_LINE_FACTOR, quantisePercent, type LineSpacing } from './line-model.js';

/**
 * One rung: the pair of attributes PowerPoint writes into `a:normAutofit`.
 *
 * Both are in thousandths of a percent, the units the attributes use, so a
 * value read from a file goes straight in and one written out goes straight
 * back - there is no scaling step in which a factor of a thousand can be lost.
 */
export interface AutofitScale {
  /** `a:normAutofit/@fontScale`. */
  readonly fontScale: number;
  /** `a:normAutofit/@lnSpcReduction`. */
  readonly lnSpcReduction: number;
}

/**
 * The ladder, in the order PowerPoint tries it.
 *
 * Font scale descending, and within one font scale the smaller reduction
 * first. That ordering is measured, not assumed: at 32pt and at 11pt the
 * rounding of `size x scale` makes `(85000, 10000)` a *taller* rung than
 * `(92500, 20000)`, and PowerPoint takes the second anyway - so "the first rung
 * in this order that fits" is right and "the tallest rung that fits" is wrong,
 * scoring 3066 of 3262.
 *
 * The font scales step by 7.5 points of a percent from 100 down to 25, and the
 * reduction is 20% for all of them except the top three, which carry a smaller
 * one as well. There is no rung below 25%: text that does not fit there is left
 * overflowing.
 */
export const AUTOFIT_LADDER: readonly AutofitScale[] = [
  { fontScale: 100000, lnSpcReduction: 0 },
  { fontScale: 100000, lnSpcReduction: 10000 },
  { fontScale: 92500, lnSpcReduction: 0 },
  { fontScale: 92500, lnSpcReduction: 10000 },
  { fontScale: 92500, lnSpcReduction: 20000 },
  { fontScale: 85000, lnSpcReduction: 10000 },
  { fontScale: 85000, lnSpcReduction: 20000 },
  { fontScale: 77500, lnSpcReduction: 20000 },
  { fontScale: 70000, lnSpcReduction: 20000 },
  { fontScale: 62500, lnSpcReduction: 20000 },
  { fontScale: 55000, lnSpcReduction: 20000 },
  { fontScale: 47500, lnSpcReduction: 20000 },
  { fontScale: 40000, lnSpcReduction: 20000 },
  { fontScale: 32500, lnSpcReduction: 20000 },
  { fontScale: 25000, lnSpcReduction: 20000 },
];

/* -------------------------------------------------------------------------- */
/* the arithmetic                                                             */
/* -------------------------------------------------------------------------- */

/** Thousandths of a percent, which is what both attributes hold. */
const FULL_SCALE = 100000;

/**
 * The smallest line spacing PowerPoint will lay out, as a fraction of the line
 * box.
 *
 * A 15% spacing reduced by 20% is -5%, and PowerPoint draws it at one per cent
 * of the line box rather than at zero or at something negative. Measured at
 * five sizes: 8pt gives 0.095pt a line where 1% of the box is 0.096, and 40pt
 * gives 0.480 where 1% is 0.480.
 */
const MIN_SPACING = 0.01;

function checkScale(value: number, what: string): void {
  if (!Number.isFinite(value) || value < 0) {
    throw new TextError(
      'TEXT_AUTOFIT_SCALE',
      `${what} ${String(value)} is not a non-negative percentage`,
      String(value),
    );
  }
}

/**
 * The size a run is actually drawn at, in points.
 *
 * `round(nominal x fontScale)` to a **whole point**, halves up - measured on
 * seventy-seven direct advance readings, against no rounding (35/77), the
 * nearest half point (41/77), the nearest quarter (38/77) and round-half-to-even
 * (74/77, refuted by five rungs of a 20pt sweep where the product lands exactly
 * on a half).
 *
 * The exception is the one a plausible implementation gets wrong: a `@fontScale`
 * of exactly 100% - or none at all - leaves the size alone, fraction included.
 * A 10.5pt run at the rung that only reduces the line spacing stays 10.5pt, and
 * rounding it to 11 there is a visible half point on every line.
 */
export function effectiveFontSize(sz: number, fontScale = FULL_SCALE): number {
  if (!Number.isFinite(sz) || sz <= 0) {
    throw new TextError('TEXT_SIZE', `font size ${String(sz)} is not a positive size`, String(sz));
  }
  checkScale(fontScale, 'a:normAutofit/@fontScale');
  const points = sz / 100;
  if (fontScale === FULL_SCALE) return points;
  return Math.round((points * fontScale) / FULL_SCALE);
}

/**
 * Baseline-to-baseline distance under an autofit scale, in points.
 *
 * The two halves of this are separately measured and separately surprising:
 *
 * - A percentage `a:lnSpc` has the reduction **subtracted from it**, and the
 *   difference is quantised to a whole percent afterwards. `quantise(p) - r` and
 *   `quantise(p - r)` are the same number until one of them is a fraction of a
 *   percent, and a 149.6% spacing reduced by 12.5% is 137%, not 137.5%. Scored
 *   77/77 against 70/77 for quantising first.
 * - An exact-point `a:lnSpc` **ignores the reduction**. 30pt stays 30pt at every
 *   rung, which is why a paragraph with exact line spacing cannot be autofitted
 *   shorter and why `ln-pts` produced a staircase four points wide.
 */
export function autofitAdvance(
  effectiveSizePt: number,
  lnSpcReduction = 0,
  lnSpc?: LineSpacing,
): number {
  checkScale(lnSpcReduction, 'a:normAutofit/@lnSpcReduction');
  if (lnSpc !== undefined && lnSpc.kind === 'points') {
    if (!Number.isFinite(lnSpc.value) || lnSpc.value < 0) {
      throw new TextError(
        'TEXT_LINE_SPACING',
        `a:spcPts/@val ${String(lnSpc.value)} is not a non-negative length`,
        String(lnSpc.value),
      );
    }
    return lnSpc.value / 100;
  }
  const stated = lnSpc?.value ?? FULL_SCALE;
  checkScale(stated, 'a:spcPct/@val');
  // The difference is clamped before it is quantised rather than after, which
  // is the same answer - a negative difference quantises to a negative and the
  // one-per-cent floor takes over either way - and keeps a reduction larger
  // than the spacing from handing `quantisePercent` a value its contract
  // forbids.
  const multiple = Math.max(MIN_SPACING, quantisePercent(Math.max(0, stated - lnSpcReduction)));
  return multiple * NATURAL_LINE_FACTOR * effectiveSizePt;
}

/** One paragraph, already laid out at some candidate scale. */
export interface ParagraphBox {
  /** How many lines it wrapped into at this scale. At least one. */
  readonly lines: number;
  /** `a:rPr/@sz` in hundredths of a point, before any scale. */
  readonly sz: number;
  /** How the last line divides about its baseline: a face's box, or `sharedSplit` of several. */
  readonly box: BaselineSplit;
  readonly lnSpc?: LineSpacing | undefined;
  readonly spcBef?: LineSpacing | undefined;
  readonly spcAft?: LineSpacing | undefined;
}

/**
 * `a:spcBef` or `a:spcAft` in points.
 *
 * A percentage is a fraction of the **scaled** 1.2 line box, so it shrinks with
 * the font; an exact length is used **raw** and does not. Both halves are
 * measured - 36/36 on the emitted rungs against 30/36 for scaling the exact
 * lengths and 24/36 for reading the percentage as a fraction of the font size
 * rather than of the box.
 */
export function paragraphSpace(value: LineSpacing | undefined, effectiveSizePt: number): number {
  if (value === undefined) return 0;
  if (value.kind === 'points') {
    if (!Number.isFinite(value.value) || value.value < 0) {
      throw new TextError(
        'TEXT_LINE_SPACING',
        `a:spcPts/@val ${String(value.value)} is not a non-negative length`,
        String(value.value),
      );
    }
    return value.value / 100;
  }
  checkScale(value.value, 'a:spcPct/@val');
  return (value.value / FULL_SCALE) * NATURAL_LINE_FACTOR * effectiveSizePt;
}

/**
 * The height a laid-out text body occupies, in points.
 *
 * `spcFirstLastPara` decides whether the outer two spacing terms count, and it
 * **defaults false** - the first paragraph's `spcBef` and the last's `spcAft`
 * are dropped. Measured both ways round: on the emitted rungs (36/36 against
 * 28/36) and on the block height PowerPoint reports for a body it is not
 * autofitting at all (18/18).
 *
 * With it on, the first paragraph's space is above its first line and the last's
 * below its last (T15, 36/36).
 */
export function textBodyHeight(
  paragraphs: readonly ParagraphBox[],
  scale: AutofitScale,
  spcFirstLastPara = false,
): number {
  if (paragraphs.length === 0) return 0;
  const count = paragraphs.length;
  let total = 0;
  let finalAdvance = 0;
  let finalLastLine = 0;
  for (const [index, paragraph] of paragraphs.entries()) {
    if (!Number.isInteger(paragraph.lines) || paragraph.lines < 1) {
      throw new TextError(
        'TEXT_LINE_COUNT',
        `paragraph ${String(index)} has ${String(paragraph.lines)} lines`,
        String(paragraph.lines),
      );
    }
    const effective = effectiveFontSize(paragraph.sz, scale.fontScale);
    const advance = autofitAdvance(effective, scale.lnSpcReduction, paragraph.lnSpc);
    total += paragraph.lines * advance;
    if (index === count - 1) {
      finalAdvance = advance;
      finalLastLine = lastLineHeight(advance, effective, paragraph.box);
    }
    const first = index === 0;
    const last = index === count - 1;
    if (spcFirstLastPara || !first) total += paragraphSpace(paragraph.spcBef, effective);
    if (spcFirstLastPara || !last) total += paragraphSpace(paragraph.spcAft, effective);
  }
  // One last line for the whole body, not one per paragraph. Measured: a body
  // of eight single-line paragraphs is seven advances and one last line, not
  // eight last lines - the two differ by 8% at 150% spacing and the fixture
  // separates them on hundreds of probes.
  //
  // Every probe held the paragraphs identical, so a body whose *last*
  // paragraph has a different size or line spacing from the others is
  // generalisation rather than measurement. It is the only reading consistent
  // with what was measured, and the ADR records it as open.
  //
  // With `spcFirstLastPara` the last line takes a full advance instead of the
  // trimmed height, measured in T6 over five line spacings.
  return spcFirstLastPara ? total : total - finalAdvance + finalLastLine;
}

/* -------------------------------------------------------------------------- */
/* the two modes                                                              */
/* -------------------------------------------------------------------------- */

/**
 * View mode: the scale a file states, applied as written.
 *
 * There is no snapping and no recomputation. A `@fontScale` of 45000 - which no
 * rung carries - is applied as 45%, and a file stating 100% on text that
 * overflows is left overflowing, because that is what PowerPoint does with a
 * file it did not write. Absent attributes mean 100% and 0%, which is the
 * schema default and also what PowerPoint emits when the text already fits.
 */
export function storedScale(fontScale?: number, lnSpcReduction?: number): AutofitScale {
  const scale: AutofitScale = {
    fontScale: fontScale ?? FULL_SCALE,
    lnSpcReduction: lnSpcReduction ?? 0,
  };
  checkScale(scale.fontScale, 'a:normAutofit/@fontScale');
  checkScale(scale.lnSpcReduction, 'a:normAutofit/@lnSpcReduction');
  return scale;
}

export interface AutofitRequest {
  /**
   * The height the text has to fit in, in points: the shape height less `tIns`
   * and `bIns`.
   *
   * Measured 20/20 against 12/20 for testing against the shape height itself,
   * so the insets are the caller's to subtract and are named here rather than
   * passed as a rectangle, to make forgetting them harder.
   */
  readonly bodyHeightPt: number;
  /** `a:bodyPr/@spcFirstLastPara`, resolved. Absent behaves as false. */
  readonly spcFirstLastPara?: boolean | undefined;
  /**
   * Lay the text out at a candidate scale and report each paragraph.
   *
   * A callback rather than a fixed list because the line count is a consequence
   * of the scale: shrinking the font rewraps the text, and a fit test that used
   * one line count for every rung would be wrong on every paragraph that wraps.
   * Use `effectiveFontSize` to get the size to wrap at.
   */
  readonly layout: (scale: AutofitScale) => readonly ParagraphBox[];
}

export interface AutofitResult {
  readonly scale: AutofitScale;
  /** The paragraphs as `layout` reported them at the chosen scale. */
  readonly paragraphs: readonly ParagraphBox[];
  /** The height those paragraphs occupy, in points. */
  readonly heightPt: number;
  /** True when even the last rung overflows, so the text is drawn overflowing. */
  readonly overflows: boolean;
}

/**
 * Edit mode: recompute the scale the way PowerPoint does.
 *
 * Walks `AUTOFIT_LADDER` and takes the first rung whose laid-out text fits,
 * falling back to the last rung - which is what PowerPoint does, leaving the
 * text overflowing rather than shrinking past 25%.
 *
 * Never emit a scale this did not return. PowerPoint re-snaps anything else to
 * a rung the next time the text is touched, and the text visibly jumps.
 */
export function fitAutofit(request: AutofitRequest): AutofitResult {
  if (!Number.isFinite(request.bodyHeightPt)) {
    throw new TextError(
      'TEXT_AUTOFIT_HEIGHT',
      `body height ${String(request.bodyHeightPt)} is not a usable length`,
      String(request.bodyHeightPt),
    );
  }
  const spcFirstLastPara = request.spcFirstLastPara ?? false;
  let last: AutofitResult | undefined;
  for (const scale of AUTOFIT_LADDER) {
    const paragraphs = request.layout(scale);
    const heightPt = textBodyHeight(paragraphs, scale, spcFirstLastPara);
    // The height is a sum of products of measured lengths and stated ratios, so
    // a rung that fits exactly - and several do, at every whole-point box - can
    // land a few ulps above the box. The tolerance is four orders of magnitude
    // below the quarter point a box height can be stated in.
    if (heightPt <= request.bodyHeightPt + 1e-7) {
      return { scale, paragraphs, heightPt, overflows: false };
    }
    last = { scale, paragraphs, heightPt, overflows: true };
  }
  if (last === undefined) throw new TextError('TEXT_AUTOFIT_SCALE', 'the ladder is empty', null);
  return last;
}

/* -------------------------------------------------------------------------- */
/* the other autofit                                                          */
/* -------------------------------------------------------------------------- */

/**
 * The height `a:spAutoFit` gives a shape, in points.
 *
 * The text height plus both insets, times a constant just under one per cent
 * over. 181 probes across four faces bracket it in
 * `[1.009764816, 1.009766650]`, and it scales the insets as well as the text,
 * so it is not a font metric - it is slack PowerPoint adds so the text it just
 * measured definitely fits. What it *is* remains open; see the ADR.
 *
 * The value here is `517/512`, which sits inside that bracket. A dyadic
 * rational inside a measured range is a better guess at what a program computed
 * than the range's midpoint is, and every probe reproduces from it - but it is
 * a guess about the *form* of a number whose *value* is measured, and the ADR
 * says so.
 *
 * PowerPoint applies the result only when it differs from the current height by
 * more than a couple of points: the boxes from 87 to 90pt were all left alone
 * against a target of 87.244. That hysteresis is deliberately **not**
 * implemented here, because this function answers "how tall should the shape
 * be" and the decision to leave a shape alone belongs to the command that
 * resizes it.
 */
export const SHAPE_AUTOFIT_SLACK = 517 / 512;

export function requiredShapeHeight(
  paragraphs: readonly ParagraphBox[],
  insets: { readonly topPt: number; readonly bottomPt: number },
  scale: AutofitScale = { fontScale: FULL_SCALE, lnSpcReduction: 0 },
  spcFirstLastPara = false,
): number {
  const text = textBodyHeight(paragraphs, scale, spcFirstLastPara);
  if (!Number.isFinite(insets.topPt) || !Number.isFinite(insets.bottomPt)) {
    throw new TextError(
      'TEXT_AUTOFIT_HEIGHT',
      `insets ${String(insets.topPt)}/${String(insets.bottomPt)} are not usable lengths`,
      null,
    );
  }
  return SHAPE_AUTOFIT_SLACK * (text + insets.topPt + insets.bottomPt);
}
