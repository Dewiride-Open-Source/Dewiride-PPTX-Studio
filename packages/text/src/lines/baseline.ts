/**
 * Where a line's baseline sits, and how tall the last line of a block is.
 *
 * Both follow from the typeface's own box, at every spacing and in every face measured.
 * `corpus/ground-truth/line-spacing.json`, ADR 0067.
 */

import { TextError } from '../errors.js';

import { NATURAL_LINE_FACTOR } from './line-model.js';
import { createMeasuringContext, cssFamily, type MeasuringContext } from '../runs/measure.js';

/** How a natural line divides above and below its baseline; only the proportion matters. */
export interface BaselineSplit {
  readonly ascent: number;
  readonly descent: number;
}

/**
 * A typeface's own box, as fractions of the em.
 *
 * `ascent + descent` is routinely more than one and sometimes more than 1.2 -
 * Verdana's is 1.215 - so this is not a subdivision of the em and the box it
 * divides is the line box.
 */
export interface FaceBox extends BaselineSplit {
  /**
   * The ideographic baseline below the alphabetic one, as a fraction of the em.
   *
   * Only vertical text reads it: an upright glyph's baseline sits `1 - this`
   * from the leading edge of its cell. ADR 0039.
   */
  readonly ideographic: number;
}

/** How much of a line falls above its baseline once it is spaced past its natural height. */
const ABOVE = 0.75;

function checkLength(value: number, what: string): void {
  if (!Number.isFinite(value) || value < 0) {
    throw new TextError(
      'TEXT_FACE_METRICS',
      `${what} of ${String(value)}pt is not a length`,
      String(value),
    );
  }
}

/** The share of a box that is below its baseline. */
function shareBelow({ ascent, descent }: BaselineSplit): number {
  const total = ascent + descent;
  if (!Number.isFinite(total) || total <= 0 || ascent < 0 || descent < 0) {
    throw new TextError(
      'TEXT_FACE_METRICS',
      `a face box of ${String(ascent)} over ${String(descent)} is not a box`,
      String(total),
    );
  }
  return descent / total;
}

/** A line's descent in points, where a box divides the natural line of 1.2 em (T8). */
export function naturalDescent(sizePt: number, box: BaselineSplit): number {
  checkLength(sizePt, 'a font size');
  return NATURAL_LINE_FACTOR * sizePt * shareBelow(box);
}

/** The split of a line of upright or stacked glyphs, which are centred on it whatever the face. */
export const CENTRED_SPLIT: BaselineSplit = { ascent: 0.5, descent: 0.5 };

/** How far below the middle of a turned line a face's baseline lies, where its box is centred. */
export function centredDrop(sizePt: number, { ascent, descent }: BaselineSplit): number {
  checkLength(sizePt, 'a font size');
  return ((ascent - descent) / 2) * sizePt;
}

/**
 * The split of a line of several faces: the tallest part above the baseline over the deepest below,
 * each part's natural line first divided by its own face, at the size it is drawn.
 */
export function sharedSplit(
  parts: readonly { readonly box: BaselineSplit; readonly sizePt: number }[],
): BaselineSplit {
  let ascent = 0;
  let descent = 0;
  for (const { box, sizePt } of parts) {
    checkLength(sizePt, 'a font size');
    const below = shareBelow(box);
    ascent = Math.max(ascent, (1 - below) * sizePt);
    descent = Math.max(descent, below * sizePt);
  }
  return { ascent, descent };
}

/**
 * The height of a block's last line, in points.
 *
 * Three quarters of the advance and the descent, which counts for a quarter of a natural line at
 * most; up to four descents, or single spacing if that is more, the advance is kept whole.
 */
export function lastLineHeight(advancePt: number, sizePt: number, box: BaselineSplit): number {
  checkLength(advancePt, 'a line');
  const descent = naturalDescent(sizePt, box);
  const natural = NATURAL_LINE_FACTOR * sizePt;
  const trimmed = ABOVE * advancePt + Math.min(descent, (1 - ABOVE) * natural);
  const whole = Math.max(natural, descent / (1 - ABOVE));
  // Single spacing lands exactly on the boundary, so binary rounding must not choose the side.
  return advancePt <= whole + 1e-9 ? Math.max(advancePt, trimmed) : trimmed;
}

/** How far below the top of its line a baseline sits, in points: every line, not only the last. */
export function baselineDrop(advancePt: number, sizePt: number, box: BaselineSplit): number {
  return lastLineHeight(advancePt, sizePt, box) - naturalDescent(sizePt, box);
}

/**
 * The size a face box is measured at.
 *
 * Chromium rounds the box to whole pixels, so the ratio read off a small size is
 * quantised: at 100px Arial reads 0.2250 where the answer is 0.2276, which is
 * half a point out at 54pt.
 */
export const FACE_BOX_PX = 1000;

/** U+4E00, the one character every CJK face has and no Latin face does. */
const IDEOGRAPH = '一';

/**
 * The ideographic baseline, below the alphabetic one, as a fraction of the em.
 *
 * Canvas reports a baseline under the alphabetic one as negative, and a face
 * with no ideographic metric of its own answers with its descent. Zero is the
 * reading for a face that answers with nothing usable, which puts an upright
 * glyph's alphabetic baseline on the trailing edge of its cell.
 */
function ideographicOffset(ctx: MeasuringContext): number {
  const offset = -ctx.measureText(IDEOGRAPH).ideographicBaseline / FACE_BOX_PX;
  return Number.isFinite(offset) && offset > 0 && offset < 1 ? offset : 0;
}

/** Measures a typeface's box on the same surface the measurer uses. */
export interface FaceBoxProbe {
  box(family: string): FaceBox;
}

/**
 * A probe over one `OffscreenCanvas`, caching each face.
 *
 * A slide asks for the same handful of families thousands of times and the
 * answer cannot change while the page is open.
 */
export function createFaceBoxProbe(context?: MeasuringContext): FaceBoxProbe {
  const ctx = context ?? createMeasuringContext();
  const cache = new Map<string, FaceBox>();
  return {
    box(family: string): FaceBox {
      const cached = cache.get(family);
      if (cached !== undefined) return cached;
      ctx.font = `${String(FACE_BOX_PX)}px ${cssFamily(family)}`;
      ctx.letterSpacing = '0px';
      ctx.fontKerning = 'normal';
      const metrics = ctx.measureText('Hxg');
      const box: FaceBox = {
        ascent: metrics.fontBoundingBoxAscent / FACE_BOX_PX,
        descent: metrics.fontBoundingBoxDescent / FACE_BOX_PX,
        ideographic: ideographicOffset(ctx),
      };
      naturalDescent(1, box);
      cache.set(family, box);
      return box;
    },
  };
}
