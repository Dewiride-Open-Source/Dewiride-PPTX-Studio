/**
 * The band an inset pen paints of a line: all of its width to the right of the way the line runs,
 * inside an outline that goes round to the right and outside any other (C13, `inset`, `side`; ADR
 * 0071).
 */

import type { PathSegment, Point } from '@pptx-studio/geometry';
import type { ResolvedLine } from '@pptx-studio/paint';

import { turnAbout } from './round.js';
import { ringOf, wayTo } from './track.js';

export interface BandPen {
  /** How wide the band is, which is half the pen its line is stroked with. */
  readonly width: number;
  readonly cap: 'round' | 'flat';
  readonly join: ResolvedLine['join'];
}

/** The way a leg of a line runs, a unit long. */
type Heading = Point;

/**
 * How far a line turns from one heading to another, in radians: over nought to the right, or where
 * it doubles back (C13, `doubled`).
 */
const turnFrom = (a: Heading, b: Heading): number => {
  const turned = Math.atan2(a.x * b.y - a.y * b.x, a.x * b.x + a.y * b.y);
  return turned === -Math.PI ? Math.PI : turned;
};

/** The least cosine of a turn that a round join takes as no corner (C13, `slight`). */
const SLIGHT = 0.99;

const lineTo = (to: Point): PathSegment => ({ kind: 'line', to });

/** The far side of a band along so many corners: its first point, and what it goes on with. */
function farSide(
  corners: readonly Point[],
  closed: boolean,
  { width, join }: BandPen,
): readonly PathSegment[] {
  const beside = ({ x, y }: Point, heading: Heading): Point => ({
    x: x - heading.y * width,
    y: y + heading.x * width,
  });
  const headings = corners.flatMap((from, i): Heading[] => {
    const to = corners[i + 1] ?? (closed ? corners[0] : undefined);
    const way = to === undefined ? null : wayTo(from, to);
    return way === null ? [] : [way];
  });
  return corners.flatMap((corner, i): readonly PathSegment[] => {
    const to = headings[i];
    const from = headings[i - 1] ?? (closed ? headings.at(-1) : undefined);
    if (from === undefined || to === undefined) {
      const only = from ?? to;
      return only === undefined ? [] : [lineTo(beside(corner, only))];
    }
    const [own, other] = [beside(corner, from), beside(corner, to)];
    const turned = turnFrom(from, to);
    // It goes on from beside the end of the leg the line came along.
    if (join.kind === 'round' && Math.cos(turned) >= SLIGHT) return [lineTo(own)];
    // The two sides of a corner meet so many widths from it.
    const reach = 1 / Math.cos(turned / 2);
    if (turned < 0 && join.kind === 'miter' && reach <= join.limit) {
      const middle = { x: (own.x + other.x) / 2, y: (own.y + other.y) / 2 };
      const out = reach * reach;
      return [
        lineTo({
          x: corner.x + (middle.x - corner.x) * out,
          y: corner.y + (middle.y - corner.y) * out,
        }),
      ];
    }
    // What turns to the left opens a gap on the right, and what turns to the right crosses itself
    // there.
    if (turned < 0 && join.kind === 'round')
      return [lineTo(own), ...turnAbout(corner, own, turned)];
    return [lineTo(own), lineTo(other)];
  });
}

const figure = ([first, ...rest]: readonly PathSegment[]): readonly PathSegment[] =>
  first === undefined || !('to' in first)
    ? []
    : [{ kind: 'move', to: first.to }, ...rest, { kind: 'close' }];

/** A band as the outline it is filled as, by the corners of its line. */
export function bandAlong(
  line: readonly Point[],
  closed: boolean,
  pen: BandPen,
): readonly PathSegment[] {
  const corners = closed ? ringOf(line) : line;
  const [first, end] = [corners[0], corners.at(-1)];
  if (first === undefined || end === undefined || corners.length < 2) return [];
  const far = farSide(corners, closed, pen);
  const back = corners.toReversed().map(lineTo);
  // Each side of an outline is a round of its own, the one the other way about.
  if (closed) return [...figure(far), ...figure(back)];
  const cap = (from: Point | undefined, to: Point): readonly PathSegment[] =>
    pen.cap === 'flat' || from === undefined
      ? []
      : turnAbout({ x: (from.x + to.x) / 2, y: (from.y + to.y) / 2 }, from, -Math.PI);
  const [begun, ended] = [far[0], far.at(-1)].map((side) =>
    side !== undefined && 'to' in side ? side.to : undefined,
  );
  return figure([...far, ...cap(ended, end), ...back, ...cap(first, begun ?? first)]);
}
