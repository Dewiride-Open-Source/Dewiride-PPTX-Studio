/**
 * Where a line lies among the pixels of a device whose scale is named: its shape's box is on whole
 * pixels of the slide, and an odd pen half a pixel on (F3, C13; ADR 0071).
 */

import type { PathSegment, Point } from '@pptx-studio/geometry';

import {
  EMU_PER_POINT,
  framePoint,
  inverseFramePoint,
  isAslant,
  swapsExtents,
  type Frame,
  type Vec,
} from '../transform.js';

import type { InPixels } from './round.js';
import { apart, SAME } from './track.js';

/** A pixel of a slide 3,840 wide, which a curve is cut for where no scale is named. */
const FINE: Vec = { x: EMU_PER_POINT / 4, y: EMU_PER_POINT / 4 };

/** What a step along a shape's own axes comes to in pixels of the slide it is turned on. */
export function inPixelsOn(frame: Frame, pixel: Vec | null): InPixels {
  const { x: across, y: down } = pixel ?? FINE;
  const corner = framePoint(frame, { x: 0, y: 0 });
  return (step) => {
    const { x, y } = framePoint(frame, step);
    return { x: (x - corner.x) / across, y: (y - corner.y) / down };
  };
}

/** A millionth of a pixel, for a half that a turned shape's rounding put just under itself. */
const SLACK = 1e-6;

/**
 * The whole pixel a length is nearest, a half away from nothing (C12, `brush`), and `shift` past
 * it.
 */
export const wholePixel = (at: number, pixel: number, shift: number): number =>
  Math.sign(at) * Math.floor(Math.abs(at) / pixel + 0.5 + SLACK) * pixel + shift;

/**
 * A turn less than this, in radians, is none: a curve that goes on straight may be off by a file's
 * rounding.
 */
const STRAIGHT_ON = 1e-3;

/**
 * Whether an outline never turns to one side at a corner and to the other at another, nor doubles
 * back.
 */
function turnsOneWay(corners: readonly Point[]): boolean {
  const legs = corners.flatMap((from, i): Vec[] => {
    const to = corners[(i + 1) % corners.length] ?? from;
    return apart(from, to) <= SAME ? [] : [{ x: to.x - from.x, y: to.y - from.y }];
  });
  const turns = legs.map((a, i) => {
    const b = legs[(i + 1) % legs.length] ?? a;
    return Math.atan2(a.x * b.y - a.y * b.x, a.x * b.x + a.y * b.y);
  });
  if (turns.some((by) => Math.abs(by) === Math.PI)) return false;
  return turns.every((by) => by > -STRAIGHT_ON) || turns.every((by) => by < STRAIGHT_ON);
}

/**
 * Where an inset pen puts the points of a closed outline: `by` further out each way, stretched
 * about the middle of its box, where the outline turns one way at every corner (C13, `grown`).
 */
export function growthOf(corners: readonly Point[], by: Vec): (point: Point) => Point {
  if (!turnsOneWay(corners)) return (point) => point;
  const along = (axis: keyof Vec): ((v: number) => number) => {
    const all = corners.map((corner) => corner[axis]);
    const [low, high] = [Math.min(...all), Math.max(...all)];
    const middle = (low + high) / 2;
    return (v) =>
      high === low ? v : middle + ((v - middle) * (high - low + 2 * by[axis])) / (high - low);
  };
  const [x, y] = [along('x'), along('y')];
  return (point) => ({ x: x(point.x), y: y(point.y) });
}

/**
 * A frame with its box on whole pixels of the slide, in which PowerPoint draws a shape's geometry
 * (C13, `grid`), or `null` for one turned by other than quarters, which lies where it is turned.
 */
export function frameOnPixels(frame: Frame, pixel: Vec): Frame | null {
  if (isAslant(frame)) return null;
  const { x, y, cx, cy } = frame;
  const sideways = swapsExtents(frame.rot);
  const [halfAcross, halfDown] = sideways ? [cy / 2, cx / 2] : [cx / 2, cy / 2];
  const [middle, centre] = [x + cx / 2, y + cy / 2];
  const left = wholePixel(middle - halfAcross, pixel.x, 0);
  const right = wholePixel(middle + halfAcross, pixel.x, 0);
  const top = wholePixel(centre - halfDown, pixel.y, 0);
  const bottom = wholePixel(centre + halfDown, pixel.y, 0);
  const [across, down] = [right - left, bottom - top];
  const size = sideways ? { cx: down, cy: across } : { cx: across, cy: down };
  return {
    ...frame,
    ...size,
    x: (left + right - size.cx) / 2,
    y: (top + bottom - size.cy) / 2,
  };
}

/**
 * A path in the coordinates of one frame, in those of another that is turned alike, and `shift`
 * further right and down the slide.
 */
export function movedOver(
  segments: readonly PathSegment[],
  from: Frame,
  to: Frame,
  shift: number,
): readonly PathSegment[] {
  const { x, y } = framePoint(from, { x: 0, y: 0 });
  const by = inverseFramePoint(to, { x: x + shift, y: y + shift });
  const move = (point: Point): Point => ({ x: point.x + by.x, y: point.y + by.y });
  return segments.map((segment): PathSegment => {
    switch (segment.kind) {
      case 'close':
        return segment;
      case 'move':
      case 'line':
        return { ...segment, to: move(segment.to) };
      case 'quad':
        return { ...segment, c1: move(segment.c1), to: move(segment.to) };
      case 'cubic':
        return { ...segment, c1: move(segment.c1), c2: move(segment.c2), to: move(segment.to) };
      case 'arc':
        return { ...segment, from: move(segment.from), to: move(segment.to) };
    }
  });
}

/** Half a pixel the way a leg of a line goes, along the axis it goes further on. */
function aheadOf(from: Point, to: Point, pixel: Vec): Vec {
  const [dx, dy] = [to.x - from.x, to.y - from.y];
  const flat = Math.abs(dx) / pixel.x >= Math.abs(dy) / pixel.y;
  return flat
    ? { x: (Math.sign(dx) * pixel.x) / 2, y: 0 }
    : { x: 0, y: (Math.sign(dy) * pixel.y) / 2 };
}

/**
 * What a pixel on its corner sweeps along a line, an outline to each stretch that goes on one way
 * (C12, `hair`; C13, `thin`).
 */
export function sweptAlong(line: readonly Point[], pixel: Vec): readonly (readonly Point[])[] {
  const stretches: { readonly ahead: Vec; readonly corners: Point[] }[] = [];
  line.slice(1).forEach((to, i) => {
    const from = line[i] ?? to;
    const ahead = aheadOf(from, to, pixel);
    const last = stretches.at(-1);
    if (last?.ahead.x === ahead.x && last.ahead.y === ahead.y) last.corners.push(to);
    else stretches.push({ ahead, corners: [from, to] });
  });
  return stretches.map(({ ahead, corners }) => {
    // To the right of the way it goes: all of them wind alike, and a fill unites them.
    const aside = { x: (-Math.sign(ahead.y) * pixel.x) / 2, y: (Math.sign(ahead.x) * pixel.y) / 2 };
    const on =
      (by: Vec, times: 1 | -1) =>
      ({ x, y }: Point): Point => ({ x: x + by.x * times, y: y + by.y * times });
    return [
      ...corners.map(on(aside, -1)),
      ...corners.slice(-1).map(on(ahead, 1)),
      ...corners.toReversed().map(on(aside, 1)),
      ...corners.slice(0, 1).map(on(ahead, -1)),
    ];
  });
}
