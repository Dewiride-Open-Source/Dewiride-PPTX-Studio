/**
 * The five heads a line can end in, and what each takes of the line it ends.
 *
 * Read off an EMF export, which holds a head as the outline it is drawn as (C13,
 * `corpus/ground-truth/line-ends/figures.json`; ADR 0071).
 */

import { PaintError } from '../errors.js';
import { EMU_PER_POINT, type LineEnd, type LineEndSize } from './line.js';

/** A corner of a head: how far back along the line from its end, and how far to the side. */
export type HeadCorner = readonly [back: number, side: number];

export type HeadFigure =
  | { readonly kind: 'polygon'; readonly corners: readonly HeadCorner[] }
  /** Centred on the line's end. */
  | { readonly kind: 'ellipse'; readonly along: number; readonly across: number }
  /**
   * A V stroked with the line's own pen: round at its two ends, mitred to a point at the line's.
   */
  | { readonly kind: 'open'; readonly corners: readonly HeadCorner[]; readonly width: number };

/** One head, in EMU. */
export interface LineHead {
  readonly figure: HeadFigure;
  /** How far short of its end the line stops, for the head to come to its point. */
  readonly cut: number;
  /** How much further on a flat end of the line would still be out of sight under the head. */
  readonly hidden: number;
  /** The head points away from where the line is this far from its end. */
  readonly reach: number;
}

/** The six `ST_LineEndType`s. */
export const LINE_END_TYPES: readonly string[] = [
  'none',
  'triangle',
  'stealth',
  'diamond',
  'oval',
  'arrow',
];
export const LINE_END_SIZES: readonly LineEndSize[] = ['sm', 'med', 'lg'];

type BySize = Readonly<Record<LineEndSize, number>>;

/** `@len` and `@w` of every head but the open arrow, in pens. */
const SIZE: BySize = { sm: 2, med: 3, lg: 5 };
/** How deep a stealth's back is notched, by `@len`. */
const NOTCH: BySize = { sm: 1, med: 1, lg: 2 };
/** An open arrow's arms along the line by `@len`, and how far they spread to each side by `@w`. */
const ARM: BySize = { sm: 2, med: 3, lg: 4.5 };
const SPREAD: BySize = { sm: 1.25, med: 1.75, lg: 2.5 };

/** The narrowest pen the heads of a shape's line are sized from: two points. */
export const MIN_HEAD_PEN = 2 * EMU_PER_POINT;
/** What PowerPoint counts its thinnest pens in, in EMU: 2^24 ten-thousandths (C12, `least`). */
export const PEN_UNIT = 1677.7216;
/** The narrowest pen a filled head is drawn from (C12, `heads`). */
export const MIN_FILLED_PEN = 2 * PEN_UNIT;

/** The widths a head is sized from, in EMU. */
export interface HeadPens {
  /** What says where the line stops for it, and how large an open one is. */
  readonly line: number;
  /** What a filled one is drawn from. */
  readonly filled: number;
}

/** A width no more than this many times a pixel is one: a scale's rounding can put it past. */
const ONE = 1 + 1e-9;

/**
 * The widths the heads of a shape's line are sized from: two points where it is written no wider,
 * else the pen it is `drawn` with, and never under a device pixel at `pxPerPt` (F2's M8).
 *
 * On a line one pixel wide a filled head is larger by as much as a pixel is short of
 * `MIN_FILLED_PEN` (C12, `heads`).
 */
export function headPens(widthEmu: number, drawn: number, pxPerPt: number | null): HeadPens {
  const pixel = pxPerPt === null ? 0 : EMU_PER_POINT / pxPerPt;
  const line = widthEmu > MIN_HEAD_PEN ? drawn : Math.max(MIN_HEAD_PEN, pixel);
  const short = pxPerPt !== null && drawn <= pixel * ONE ? MIN_FILLED_PEN / pixel : 1;
  return { line, filled: line * Math.max(1, short) };
}

function sizeOf(sizes: BySize, size: string): number {
  if (!Object.hasOwn(sizes, size)) {
    throw new PaintError('LINE_END_SIZE', `a line end size is "${size}", not sm, med or lg`, size);
  }
  return sizes[size as LineEndSize];
}

/**
 * The head a line end draws, or `null` for none.
 *
 * `pens` are the widths it is sized from (`headPens`) and `width` the line's own as drawn, which an
 * open arrow is stroked with. Throws for a type or a size outside the schema's.
 */
export function lineHead(end: LineEnd | null, pens: HeadPens, width: number): LineHead | null {
  if (end === null || end.type === 'none') return null;
  const head = headOf(end, pens.line, width);
  if (pens.filled === pens.line || head.figure.kind === 'open') return head;
  return { ...head, figure: headOf(end, pens.filled, width).figure };
}

/** A head sized from `pen` alone. */
function headOf(end: LineEnd, pen: number, width: number): LineHead {
  const length = sizeOf(SIZE, end.len) * pen;
  const half = (sizeOf(SIZE, end.w) * pen) / 2;
  switch (end.type) {
    case 'triangle': {
      const corners: HeadCorner[] = [
        [0, 0],
        [length, half],
        [length, -half],
      ];
      const cut = length - pen / 2;
      return { figure: { kind: 'polygon', corners }, cut, hidden: 0, reach: length };
    }
    case 'stealth': {
      const notch = length - NOTCH[end.len] * pen;
      const corners: HeadCorner[] = [
        [0, 0],
        [length, half],
        [notch, 0],
        [length, -half],
      ];
      // Half way to where the head is no wider than the line, so that it is clear of the head's
      // sides.
      const hidden = Math.max(0, notch - (length * width) / (2 * half)) / 2;
      return { figure: { kind: 'polygon', corners }, cut: notch, hidden, reach: notch };
    }
    case 'diamond': {
      const corners: HeadCorner[] = [
        [-length / 2, 0],
        [0, half],
        [length / 2, 0],
        [0, -half],
      ];
      return { figure: { kind: 'polygon', corners }, cut: 0, hidden: 0, reach: length / 2 };
    }
    case 'oval':
      return {
        figure: { kind: 'ellipse', along: length / 2, across: half },
        cut: 0,
        hidden: 0,
        reach: length / 2,
      };
    case 'arrow': {
      const [arm, spread] = [ARM[end.len] * pen, SPREAD[end.w] * pen];
      // The stroke's mitre is this long past the corner of the V, in whole hundredths of its pen
      // (C13, `corner`).
      const corner = (Math.round((50 * Math.hypot(arm, spread)) / spread) * width) / 100;
      const corners: HeadCorner[] = [
        [corner + arm, spread],
        [corner, 0],
        [corner + arm, -spread],
      ];
      return { figure: { kind: 'open', corners, width }, cut: corner, hidden: 0, reach: corner };
    }
    default:
      throw new PaintError(
        'LINE_END_UNKNOWN',
        `a:headEnd/@type or a:tailEnd/@type is "${end.type}", which is not one of the six`,
        end.type,
      );
  }
}
