/** The outline a picture's border is drawn along (C15; ADR 0071). */

import type { PathSegment, Point } from '@pptx-studio/geometry';

import type { InPixels } from '../line-ends/round.js';
import { chordsAlong, ringOf, tracksOf, wayTo } from '../line-ends/track.js';

import { ringsRound, type Ring } from './rings.js';

/** The most a pointed corner is from the one it goes round, in halves of a pen. */
const POINTED = 8;

/** The sine of a turn that is only what arithmetic leaves of none, or of one right back. */
const NO_TURN = 1e-9;

const toTheLeft = ({ x, y }: Point, way: Point, by: number): Point => ({
  x: x + way.y * by,
  y: y - way.x * by,
});

/**
 * What the left side of a pen goes through at a corner: the point its two sides meet in, or one of
 * each no further off than the most; or the ends of both, where the line turns to the left or goes
 * right back.
 */
function besideCorner(corner: Point, came: Point, goes: Point, out: number): readonly Point[] {
  const cos = came.x * goes.x + came.y * goes.y;
  const turned = came.x * goes.y - came.y * goes.x;
  const [from, to] = [toTheLeft(corner, came, out), toTheLeft(corner, goes, out)];
  if (turned < -NO_TURN || (cos < 0 && turned < NO_TURN)) return [from, to];
  // The two sides meet so many halves of the pen from the corner.
  if (2 / (1 + cos) <= POINTED ** 2) {
    const by = out / (1 + cos);
    return [{ x: corner.x + (came.y + goes.y) * by, y: corner.y - (came.x + goes.x) * by }];
  }
  const on = Math.sqrt(POINTED ** 2 - 1) * out;
  return [
    { x: from.x + came.x * on, y: from.y + came.y * on },
    { x: to.x - goes.x * on, y: to.y - goes.y * on },
  ];
}

/** The left side of a pen that goes along a line, on round it or no further than its ends. */
function leftSide(line: readonly Point[], goesOn: boolean, out: number): readonly Point[] {
  const ways = line.map((corner, i) => {
    const next = line[i + 1] ?? (goesOn ? line[0] : undefined);
    return next === undefined ? null : wayTo(corner, next);
  });
  return line.flatMap((corner, i) => {
    const [came, goes] = [ways.at(i - 1) ?? null, ways[i] ?? null];
    if (came !== null && goes !== null) return besideCorner(corner, came, goes, out);
    const only = came ?? goes;
    return only === null ? [] : [toTheLeft(corner, only, out)];
  });
}

/**
 * The rings round what a path holds and a pen along it paints, by their corners. Its closed runs hold
 * what is inside an odd number of them; the pen reaches `out` to both sides, ends flat, and goes on
 * round a run that ends where it began.
 */
export function borderAlong(
  segments: readonly PathSegment[],
  out: number,
  inPixels: InPixels,
): readonly PathSegment[] {
  const runs = tracksOf(segments).map((track) => {
    const corners = chordsAlong(track, inPixels);
    const line = ringOf(corners);
    return { line, holds: track.closed, goesOn: track.closed || line.length < corners.length };
  });
  const held = ringsRound(
    runs.filter(({ holds }) => holds).map(({ line }) => line),
    (winding) => winding % 2 !== 0,
  );
  const painted = runs.flatMap(({ line, goesOn }): Ring[] => {
    const [left, right] = [leftSide(line, goesOn, out), leftSide(line.toReversed(), goesOn, out)];
    return goesOn ? [left, right] : [[...left, ...right]];
  });
  const border = ringsRound([...held, ...painted], (winding) => winding > 0);
  return border.flatMap((ring): readonly PathSegment[] => [
    ...ring.map((to, i): PathSegment => ({ kind: i === 0 ? 'move' : 'line', to })),
    { kind: 'close' },
  ]);
}
