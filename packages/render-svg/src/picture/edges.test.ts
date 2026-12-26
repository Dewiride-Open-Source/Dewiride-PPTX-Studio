/** Edges cut where they meet, against the whole points nearest to every point on their way. */

import type { Point } from '@pptx-studio/geometry';
import { describe, expect, it } from 'vitest';

import { apart, edgeOf, type Edge } from './edges.js';

/** Whole points nearest to a way, as it comes to them: of two as near, the right and the lower. */
function nearestAlong(from: Point, to: Point): readonly Point[] {
  const [dx, dy] = [to.x - from.x, to.y - from.y];
  // Where the nearest one changes is on the way at a whole number of these steps.
  const steps = 4 * Math.max(Math.abs(dx), 1) * Math.max(Math.abs(dy), 1);
  const near = (at: number, by: number, i: number): number =>
    Math.floor((2 * (steps * at + by * i) + steps) / (2 * steps));
  return Array.from({ length: steps + 1 }, (_, i) => ({
    x: near(from.x, dx, i),
    y: near(from.y, dy, i),
  })).filter(({ x, y }, i, all) => i === 0 || all[i - 1]?.x !== x || all[i - 1]?.y !== y);
}

/** How many times each edge is there, whichever way it was given. */
function counted(edges: readonly Edge[]): Record<string, number> {
  const all = new Map<string, number>();
  for (const { a, b, times } of edges) {
    const key = [a, b].map(({ x, y }) => `${String(x)} ${String(y)}`).join(' to ');
    all.set(key, (all.get(key) ?? 0) + times);
  }
  return Object.fromEntries([...all].filter(([, times]) => times !== 0));
}

describe('edges that are cut', () => {
  const SIZE = 9;
  const places = Array.from({ length: SIZE }, (_, at) => at);
  /** A side from every whole point to the next one to its right, and to the next one under it. */
  const level = places.flatMap((y) =>
    places.slice(1).map((x) => edgeOf({ x: x - 1, y }, { x, y }, 1)),
  );
  const upright = level.map(({ a, b }) => edgeOf({ x: a.y, y: a.x }, { x: b.y, y: b.x }, 1));
  // Two that cross far from all else, without which edges that meet nowhere stay whole.
  const cross = [
    edgeOf({ x: 40, y: 0 }, { x: 44, y: 4 }, 1),
    edgeOf({ x: 40, y: 4 }, { x: 44, y: 0 }, 1),
  ];
  const halves = [40, 44].flatMap((x) =>
    [0, 4].map((y) => edgeOf({ x, y }, { x: 42, y: 2 }, x === 40 ? 1 : -1)),
  );

  it('go through every corner that is the nearest whole point to some of their way', () => {
    const ends = places.flatMap((y) => places.map((x) => ({ x, y })));
    for (const from of [ends[0], ends[SIZE - 1], ends[40]]) {
      for (const to of ends) {
        const way = nearestAlong(from!, to);
        const pieces = way.slice(1).map((at, i) => edgeOf(way[i]!, at, 100));
        for (const grid of [level, [...level, ...upright]]) {
          const cut = apart([...grid, ...cross, edgeOf(from!, to, 100)]);
          expect(counted(cut)).toEqual(counted([...grid, ...halves, ...pieces]));
        }
      }
    }
  });

  it('stay whole where they meet at their ends alone, and are one where they are the same', () => {
    const [a, b, c] = [
      { x: 0, y: 0 },
      { x: 9, y: 1 },
      { x: 4, y: 7 },
    ];
    const three = [edgeOf(a, b, 1), edgeOf(b, c, 1), edgeOf(c, a, 1)];
    expect(apart(three)).toEqual(three.toSorted((e, f) => e.a.y - f.a.y));
    expect(apart([...three, edgeOf(a, b, 1), edgeOf(c, b, 1)])).toEqual([
      edgeOf(a, b, 2),
      edgeOf(c, a, 1),
    ]);
  });
});
