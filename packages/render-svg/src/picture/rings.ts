/**
 * The rings round what other rings hold, however those cross. Every point is a whole number of half
 * EMU, so which side of a line another lies on is never a matter of rounding.
 */

import type { Point } from '@pptx-studio/geometry';

import { addTo, apart, aside, edgeOf, isSame, type Edge } from './edges.js';

export type Ring = readonly Point[];

/** Halves of an EMU, which half of a pen that is an odd number of them wide comes to. */
const FINE = 2;

/** An edge, and how many times rings go round what is just left of it, or just over a level one. */
interface Wound extends Edge {
  /** Once more for every ring that goes to the right, once less for one that goes to the left. */
  before: number;
}

/** What a level line that goes down over edges comes to at one height, in this order. */
const [IS_LEVEL, ENDS, SETS_OUT] = [0, 1, 2];

interface Step {
  readonly edge: Wound;
  readonly at: Point;
  readonly does: number;
}

/** How many times rings go round what is beside each of the edges, which meet at their ends alone. */
function wound(edges: readonly Edge[]): readonly Wound[] {
  const all = edges.map((edge): Wound => ({ ...edge, before: 0 }));
  const steps = all
    .flatMap((edge): readonly Step[] =>
      edge.a.y === edge.b.y
        ? [{ edge, at: edge.a, does: IS_LEVEL }]
        : [
            { edge, at: edge.a, does: SETS_OUT },
            { edge, at: edge.b, does: ENDS },
          ],
    )
    .toSorted(
      (p, q) =>
        p.at.y - q.at.y ||
        p.does - q.does ||
        p.at.x - q.at.x ||
        aside(p.edge.a, p.edge.b, q.edge.b),
    );
  /** The edges the line crosses, from left to right. */
  const across: Wound[] = [];
  /** How many of those are to the left of a point on the line, or go through it. */
  const upTo = (point: Point): number => {
    let [low, high] = [0, across.length];
    while (low < high) {
      const middle = Math.floor((low + high) / 2);
      const edge = across[middle];
      if (edge !== undefined && aside(edge.a, edge.b, point) <= 0) low = middle + 1;
      else high = middle;
    }
    return low;
  };
  for (const { edge, does } of steps) {
    if (does === ENDS) {
      across.splice(across.indexOf(edge), 1);
      continue;
    }
    const place = upTo(edge.a);
    const left = across[place - 1];
    edge.before = left === undefined ? 0 : left.before - left.times;
    if (does === SETS_OUT) across.splice(place, 0, edge);
  }
  return all;
}

type Way = readonly [from: Point, to: Point];

/** Ways that go on from one another as rings, each turning as far to the right as it can. */
function linked(ways: readonly Way[]): readonly Ring[] {
  const keyOf = ({ x, y }: Point): string => `${String(x)} ${String(y)}`;
  const setOut = new Map<string, Way[]>();
  for (const way of ways) addTo(setOut, keyOf(way[0]), way);
  const taken = new Set<Way>();
  const after = ([from, at]: Way): Way | undefined => {
    const turn = ([, to]: Way): number =>
      Math.atan2(
        aside(from, at, to),
        (at.x - from.x) * (to.x - at.x) + (at.y - from.y) * (to.y - at.y),
      );
    const left = (setOut.get(keyOf(at)) ?? []).filter((way) => !taken.has(way));
    return left.toSorted((a, b) => turn(b) - turn(a))[0];
  };
  return ways.flatMap((first): readonly Ring[] => {
    if (taken.has(first)) return [];
    const ring: Point[] = [];
    let way: Way | undefined = first;
    while (way !== undefined) {
      taken.add(way);
      ring.push(way[0]);
      way = isSame(way[1], first[0]) ? undefined : after(way);
    }
    return [ring];
  });
}

/** A ring from its topmost point, the leftmost of those. */
function fromItsTop(ring: Ring): Ring {
  const first = ring.reduce((best, { x, y }, i) => {
    const top = ring[best];
    return top === undefined || y < top.y || (y === top.y && x < top.x) ? i : best;
  }, 0);
  return [...ring.slice(first), ...ring.slice(0, first)];
}

/**
 * The rings round all that `isHeld` by how many times rings go round it: each with what it holds on
 * its right, from its topmost point, and the last to begin first.
 */
export function ringsRound(
  rings: readonly Ring[],
  isHeld: (winding: number) => boolean,
): readonly Ring[] {
  const whole = rings.map((ring) =>
    ring.map(({ x, y }) => ({ x: Math.round(x * FINE), y: Math.round(y * FINE) })),
  );
  const all = apart(
    whole.flatMap((ring) =>
      ring.map((from, i) => edgeOf(from, ring[(i + 1) % ring.length] ?? from, 1)),
    ),
  );
  const ways = wound(all).flatMap(({ a, b, times, before }): readonly Way[] => {
    const isLevel = a.y === b.y;
    const beyond = isHeld(isLevel ? before + times : before - times);
    if (isHeld(before) === beyond) return [];
    return [beyond === isLevel ? [a, b] : [b, a]];
  });
  return linked(ways)
    .map(fromItsTop)
    .toSorted(([p = { x: 0, y: 0 }], [q = { x: 0, y: 0 }]) => q.y - p.y || q.x - p.x)
    .map((ring) => ring.map(({ x, y }) => ({ x: x / FINE, y: y / FINE })));
}
