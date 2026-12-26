/**
 * The rings round what other rings hold, however those cross. Every point is a whole number of half
 * EMU, so which side of a line another lies on is never a matter of rounding.
 */

import type { Point } from '@pptx-studio/geometry';

export type Ring = readonly Point[];

/** Halves of an EMU, which half of a pen that is an odd number of them wide comes to. */
const FINE = 2;

const isSame = (a: Point, b: Point): boolean => a.x === b.x && a.y === b.y;

/** Over nought where a point is to the right of the way from one to another, and under it to the left. */
const aside = (from: Point, to: Point, { x, y }: Point): number =>
  (to.x - from.x) * (y - from.y) - (to.y - from.y) * (x - from.x);

/** A line between two points, the upper one first, or the left one of two that are level. */
interface Edge {
  readonly a: Point;
  readonly b: Point;
  /** How many more rings go from the first to the second than back. */
  readonly times: number;
}

const edgeOf = (from: Point, to: Point, times: number): Edge =>
  from.y < to.y || (from.y === to.y && from.x < to.x)
    ? { a: from, b: to, times }
    : { a: to, b: from, times: -times };

/** Edges from the top down, those between the same two points as one, and none that cancel out. */
function united(edges: readonly Edge[]): readonly Edge[] {
  const all = new Map<string, Edge>();
  for (const { a, b, times } of edges) {
    if (isSame(a, b)) continue;
    const key = [a.x, a.y, b.x, b.y].join(' ');
    all.set(key, { a, b, times: times + (all.get(key)?.times ?? 0) });
  }
  return [...all.values()].filter(({ times }) => times !== 0).toSorted((e, f) => e.a.y - f.a.y);
}

const isOn = (edge: Edge, point: Point): boolean =>
  aside(edge.a, edge.b, point) === 0 &&
  Math.min(edge.a.x, edge.b.x) <= point.x &&
  point.x <= Math.max(edge.a.x, edge.b.x) &&
  edge.a.y <= point.y &&
  point.y <= edge.b.y;

/** The points two edges share, or the one nearest to where they cross. */
function meetings(e: Edge, f: Edge): readonly Point[] {
  const [a, b] = [aside(f.a, f.b, e.a), aside(f.a, f.b, e.b)];
  const crosses =
    Math.sign(a) * Math.sign(b) < 0 &&
    Math.sign(aside(e.a, e.b, f.a)) * Math.sign(aside(e.a, e.b, f.b)) < 0;
  if (crosses) {
    const along = a / (a - b);
    const at = (axis: keyof Point): number =>
      Math.round(e.a[axis] + (e.b[axis] - e.a[axis]) * along);
    return [{ x: at('x'), y: at('y') }];
  }
  return [e.a, e.b, f.a, f.b].filter((point) => isOn(e, point) && isOn(f, point));
}

/** Edges cut wherever they meet, until they meet at their ends alone. */
function apart(edges: readonly Edge[]): readonly Edge[] {
  let all = united(edges);
  for (;;) {
    const cuts = new Map<Edge, Point[]>();
    const cut = (edge: Edge, at: Point): void => {
      if (isSame(edge.a, at) || isSame(edge.b, at)) return;
      cuts.set(edge, [...(cuts.get(edge) ?? []), at]);
    };
    all.forEach((e, i) => {
      const [left, right] = [Math.min(e.a.x, e.b.x), Math.max(e.a.x, e.b.x)];
      for (let j = i + 1; j < all.length; j++) {
        const f = all[j];
        if (f === undefined || f.a.y > e.b.y) break;
        if (Math.max(f.a.x, f.b.x) < left || Math.min(f.a.x, f.b.x) > right) continue;
        for (const at of meetings(e, f)) {
          cut(e, at);
          cut(f, at);
        }
      }
    });
    if (cuts.size === 0) return all;
    // Every cut leaves two shorter edges between whole numbers, so there is a last one.
    all = united(
      all.flatMap((edge) => {
        const { a, b, times } = edge;
        const far = ({ x, y }: Point): number => Math.hypot(x - a.x, y - a.y);
        const stops = [a, ...(cuts.get(edge) ?? []).toSorted((p, q) => far(p) - far(q)), b];
        return stops.slice(1).map((to, i) => edgeOf(stops[i] ?? a, to, times));
      }),
    );
  }
}

/**
 * How many times more to the right than to the left the rings go round what is just left of the
 * middle of an edge, or just over a level one's.
 */
function windingBeside({ a, b }: Edge, all: readonly Edge[]): number {
  const isLevel = a.y === b.y;
  const twice = { x: a.x + b.x, y: a.y + b.y };
  let winding = 0;
  for (const { a: from, b: to, times } of all) {
    if (2 * from.y > twice.y) break;
    const [ax, ay, bx, by] = [2 * from.x, 2 * from.y, 2 * to.x, 2 * to.y];
    const side = (to.x - from.x) * (twice.y - ay) - (to.y - from.y) * (twice.x - ax);
    if (!isLevel) {
      if (ay <= twice.y && twice.y < by && side < 0) winding -= times;
    } else if (ax <= twice.x !== bx <= twice.x) {
      const goesRight = ax < bx;
      if (goesRight ? side > 0 : side < 0) winding += goesRight ? times : -times;
    }
  }
  return winding;
}

type Way = readonly [from: Point, to: Point];

/** Ways that go on from one another as rings, each turning as far to the right as it can. */
function linked(ways: readonly Way[]): readonly Ring[] {
  const keyOf = ({ x, y }: Point): string => `${String(x)} ${String(y)}`;
  const setOut = new Map<string, Way[]>();
  for (const way of ways) {
    const key = keyOf(way[0]);
    setOut.set(key, [...(setOut.get(key) ?? []), way]);
  }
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
  const ways = all.flatMap((edge): readonly Way[] => {
    const { a, b, times } = edge;
    const isLevel = a.y === b.y;
    const before = windingBeside(edge, all);
    const beyond = isHeld(isLevel ? before + times : before - times);
    if (isHeld(before) === beyond) return [];
    return [beyond === isLevel ? [a, b] : [b, a]];
  });
  return linked(ways)
    .map(fromItsTop)
    .toSorted(([p = { x: 0, y: 0 }], [q = { x: 0, y: 0 }]) => q.y - p.y || q.x - p.x)
    .map((ring) => ring.map(({ x, y }) => ({ x: x / FINE, y: y / FINE })));
}
