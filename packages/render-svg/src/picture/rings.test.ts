/** The rings round what others hold, against counting how often those go round a point. */

import type { Point } from '@pptx-studio/geometry';
import { describe, expect, it } from 'vitest';

import { ringsRound, type Ring } from './rings.js';

const ring = (...at: readonly (readonly [number, number])[]): Ring =>
  at.map(([x, y]) => ({ x, y }));
const box = (x: number, y: number, w: number, h: number): Ring =>
  ring([x, y], [x + w, y], [x + w, y + h], [x, y + h]);

const atAll = (winding: number): boolean => winding !== 0;
const byTurns = (winding: number): boolean => winding % 2 !== 0;
const toTheRight = (winding: number): boolean => winding > 0;

const nextIn = (one: Ring, i: number): Point => one[(i + 1) % one.length] ?? { x: NaN, y: NaN };

/** How many times more to the right than to the left rings go round a point on none of them. */
const windingAt = ({ x, y }: Point, rings: readonly Ring[]): number =>
  rings
    .flatMap((one) => one.map((from, i) => ({ from, to: nextIn(one, i) })))
    .filter(({ from, to }) => from.y <= y !== to.y <= y)
    .filter(({ from, to }) => from.x + ((y - from.y) * (to.x - from.x)) / (to.y - from.y) > x)
    .reduce((winding, { from, to }) => winding + (to.y > from.y ? 1 : -1), 0);

const sidesOf = (rings: readonly Ring[]): readonly string[] =>
  rings
    .flatMap((one) => one.map((from, i) => [from, nextIn(one, i)]))
    .map((side) => side.map(({ x, y }) => `${String(x)} ${String(y)}`).join(' to '))
    .sort();

const offEdge = ({ x, y }: Point, a: Point, b: Point): number => {
  const [dx, dy] = [b.x - a.x, b.y - a.y];
  const long = dx * dx + dy * dy;
  const t = long === 0 ? 0 : Math.max(0, Math.min(1, ((x - a.x) * dx + (y - a.y) * dy) / long));
  return Math.hypot(a.x + t * dx - x, a.y + t * dy - y);
};

/** Whole numbers under others, the same ones every time. */
const drawnFrom = (start: number): ((under: number) => number) => {
  let seed = start;
  return (under) => {
    seed = (seed * 48271) % 2147483647;
    return seed % under;
  };
};

describe('the rings round what others hold', () => {
  it('goes round a box to the right from its top left corner, whichever way it was drawn', () => {
    const drawn = box(3, 4, 10, 6);
    const begunElsewhere = [...drawn.slice(2), ...drawn.slice(0, 2)];
    for (const one of [drawn, begunElsewhere, drawn.toReversed()]) {
      expect(ringsRound([one], atAll)).toEqual([drawn]);
      expect(ringsRound([one], byTurns)).toEqual([drawn]);
    }
    expect(ringsRound([drawn.toReversed()], toTheRight)).toEqual([]);
  });

  it('is one ring round two that overlap, and two round what only one of them holds', () => {
    const two = [box(0, 0, 10, 10), box(5, 5, 10, 10)];
    const both = ring([0, 0], [10, 0], [10, 5], [15, 5], [15, 15], [5, 15], [5, 10], [0, 10]);
    expect(ringsRound(two, toTheRight)).toEqual([both]);
    expect(ringsRound(two, byTurns)).toEqual([
      ring([10, 5], [15, 5], [15, 15], [5, 15], [5, 10], [10, 10]),
      ring([0, 0], [10, 0], [10, 5], [5, 5], [5, 10], [0, 10]),
    ]);
  });

  it('is one ring round two that share a side, whose ends stay corners of it', () => {
    expect(ringsRound([box(0, 0, 10, 10), box(10, 0, 10, 10)], atAll)).toEqual([
      ring([0, 0], [10, 0], [20, 0], [20, 10], [10, 10], [0, 10]),
    ]);
  });

  it('has a corner wherever another only touches its side', () => {
    const turned = (one: Ring, turns: number): Ring =>
      turns === 0
        ? one
        : turned(ring(...one.map(({ x, y }): [number, number] => [-y, x])), turns - 1);
    for (const turns of [0, 1, 2, 3]) {
      const [square, wedge, tip] = [
        box(-5, -5, 10, 10),
        ring([5, 0], [15, -5], [15, 5]),
        ring([5, 0]),
      ].map((one) => turned(one, turns));
      for (const two of [
        [square!, wedge!],
        [wedge!, square!],
      ]) {
        const round = ringsRound(two, atAll);
        expect(round.map((one) => one.length).toSorted()).toEqual([3, 5]);
        for (const one of round) expect(one).toContainEqual(tip![0]);
      }
    }
  });

  it('goes on round a hole that touches it under its top, whichever is drawn first', () => {
    const [outer, hole] = [box(0, 0, 30, 30), ring([30, 20], [10, 25], [10, 15])];
    const [top, through] = [ring([0, 0], [30, 0]), ring([30, 20], [10, 15], [10, 25], [30, 20])];
    const round = [...top, ...through, ...ring([30, 30], [0, 30])];
    for (const start of [0, 1, 2]) {
      const begun = [...hole.slice(start), ...hole.slice(0, start)];
      expect(ringsRound([outer, begun], byTurns)).toEqual([round]);
      expect(ringsRound([begun, outer], byTurns)).toEqual([round]);
    }
  });

  it('is two rings round two that meet at one corner, the last to begin first', () => {
    const [first, second] = [box(0, 0, 10, 10), box(10, 10, 10, 10)];
    expect(ringsRound([first, second], atAll)).toEqual([second, first]);
    expect(ringsRound([second, first], atAll)).toEqual([second, first]);
    const [left, right] = [box(0, 0, 10, 10), box(20, 0, 10, 10)];
    expect(ringsRound([left, right], atAll)).toEqual([right, left]);
  });

  it('goes the other way round a hole, which it has where one ring goes back round another', () => {
    const [outer, inner] = [box(0, 0, 30, 30), box(10, 10, 10, 10)];
    const hole = ring([10, 10], [10, 20], [20, 20], [20, 10]);
    expect(ringsRound([outer, inner], byTurns)).toEqual([hole, outer]);
    expect(ringsRound([outer, inner.toReversed()], toTheRight)).toEqual([hole, outer]);
    expect(ringsRound([outer, inner], toTheRight)).toEqual([outer]);
  });

  it('crosses where two sides do, to half of a unit', () => {
    const tie = ring([0, 0], [10, 7], [10, 0], [0, 7]);
    const [left, right] = [ring([0, 0], [5, 3.5], [0, 7]), ring([10, 0], [10, 7], [5, 3.5])];
    expect(ringsRound([tie], atAll)).toEqual([right, left]);
    expect(ringsRound([tie], toTheRight)).toEqual([left]);
    expect(ringsRound([tie.toReversed()], toTheRight)).toEqual([right]);
  });

  it('crosses at the half of a unit that is nearest', () => {
    // A side that falls by 1 in 3 crosses one 10 to the right 3.33 down, and one 20 to it 6.67.
    const slope = ring([0, 0], [30, 10], [30, 11], [0, 11]);
    const strip = ring([10, -1], [20, -1], [20, 20], [10, 20]);
    expect(ringsRound([slope, strip], (winding) => winding === 2)).toEqual([
      ring([10, 3.5], [20, 6.5], [20, 11], [10, 11]),
    ]);
  });

  it('takes a corner to the half of a unit that is nearest', () => {
    const drawn = ring([0.2, 0.3], [10.3, 0.2], [10.7, 10.8], [0.3, 10.7]);
    const taken = ring([0, 0.5], [10.5, 0], [10.5, 11], [0.5, 10.5]);
    expect(sidesOf(ringsRound([drawn], atAll))).toEqual(sidesOf([taken]));
  });

  it('goes round what is no larger than a few halves of a unit', () => {
    const sliver = ring([0, 0], [1.5, 0.5], [1, 0.5]);
    const other = ring([1.5, 0], [0.5, 0.5], [0, 0.5]);
    for (const one of [sliver, other]) expect(ringsRound([one], atAll)).toEqual([one]);
  });

  it('is a ring round each of what meets at one corner alone', () => {
    const wedgesAt = (hub: Point, count: number, on: number, wide: number): readonly Ring[] => {
      const out = (turn: number): Point => ({
        x: hub.x + Math.round(Math.cos(turn) * on),
        y: hub.y + Math.round(Math.sin(turn) * on),
      });
      const starts = Array.from({ length: count }, (_, i) => 2.5 + (i * 2 * Math.PI) / count);
      return starts.map((turn) => [hub, out(turn), out(turn + wide)]);
    };
    const cornersOf = (rings: readonly Ring[]): readonly string[] =>
      rings
        .map((one) =>
          one
            .map(({ x, y }) => `${String(x)} ${String(y)}`)
            .sort()
            .join(),
        )
        .sort();
    const next = drawnFrom(11);
    /** Wedges with room between them, each corner as far out as it happens to be. */
    const anyWedges = (): readonly Ring[] => {
      const count = 2 + next(6);
      const starts = Array.from({ length: count }, (_, i) => ((i + next(400) / 1000) * 2) / count);
      return starts.map((turn) => {
        const wide = (0.2 + next(300) / 1000) * (2 / count);
        const at = (on: number, far = 200 + next(5000)): Point => ({
          x: Math.round(Math.cos(on * Math.PI) * far),
          y: Math.round(Math.sin(on * Math.PI) * far),
        });
        return [{ x: 0, y: 0 }, at(turn), at(turn + wide)];
      });
    };
    for (const wedges of [
      wedgesAt({ x: 5000, y: 3000 }, 4, 1000, Math.PI / 4),
      wedgesAt({ x: -81, y: -92 }, 7, 20, 0.44),
      ...Array.from({ length: 200 }, anyWedges),
    ]) {
      expect(cornersOf(ringsRound(wedges, atAll))).toEqual(cornersOf(wedges));
    }
    // Two that hang from their top corner are two as well.
    const hung = [ring([50, 0], [40, 30], [20, 30]), ring([50, 0], [80, 30], [60, 30])];
    expect(ringsRound(hung, atAll).map((one) => one.length)).toEqual([3, 3]);
  });

  it('has nothing of a ring that holds nothing', () => {
    expect(ringsRound([], atAll)).toEqual([]);
    expect(ringsRound([ring([0, 0], [10, 0])], atAll)).toEqual([]);
    expect(ringsRound([ring([0, 0], [0, 10], [0, 4])], atAll)).toEqual([]);
    expect(ringsRound([ring([0, 0], [10, 4], [20, 8], [10, 4])], atAll)).toEqual([]);
    expect(ringsRound([box(0, 0, 10, 0)], atAll)).toEqual([]);
    expect(ringsRound([box(0, 0, 10, 10), box(0, 0, 10, 10).toReversed()], atAll)).toEqual([]);
  });

  it('has the rings round sides that are all but on one another, which cross on without end', () => {
    const next = drawnFrom(7);
    const [wide, long] = [6, 5_000_000];
    const upright = (): Point => ({ x: next(wide), y: next(long) });
    const level = (): Point => ({ x: next(long), y: next(wide) });
    const slanted = (): Point => {
      const on = next(long);
      return { x: on + next(wide), y: Math.round(on * 0.37) + next(wide) };
    };
    for (const cornerOf of [upright, level, slanted]) {
      for (let bundle = 0; bundle < 20; bundle++) {
        const rings = Array.from({ length: 5 }, () => Array.from({ length: 12 }, cornerOf));
        const round = ringsRound(rings, atAll);
        // Rings that cross nowhere, with what they hold on their right, are the rings round it.
        expect(sidesOf(ringsRound(round, toTheRight))).toEqual(sidesOf(round));
        const [xs, ys] = [rings.flat().map(({ x }) => x), rings.flat().map(({ y }) => y)];
        for (const { x, y } of round.flat()) {
          expect(x).toBeGreaterThanOrEqual(Math.min(...xs));
          expect(x).toBeLessThanOrEqual(Math.max(...xs));
          expect(y).toBeGreaterThanOrEqual(Math.min(...ys));
          expect(y).toBeLessThanOrEqual(Math.max(...ys));
        }
      }
    }
  });

  it('is one ring round ten thousand boxes that each lie over the next', () => {
    const [count, step] = [100, 10];
    const boxes = Array.from({ length: count ** 2 }, (_, i) =>
      box((i % count) * step, Math.floor(i / count) * step, step + 1, step + 1),
    );
    const [round, ...more] = ringsRound(boxes, atAll);
    const far = count * step + 1;
    expect(more).toEqual([]);
    expect(round?.[0]).toEqual({ x: 0, y: 0 });
    expect(round?.every(({ x, y }) => [x, y].some((at) => at === 0 || at === far))).toBe(true);
    for (const corner of box(0, 0, far, far)) expect(round).toContainEqual(corner);
  });

  it('holds what it should of three hundred tangles, and has it on its right', () => {
    const next = drawnFrom(20261226);
    let told = 0;
    for (let tangle = 0; tangle < 300; tangle++) {
      // Corners on a coarse grid, so that rings share corners, sides and lengths of sides.
      const rings = Array.from({ length: 1 + next(4) }, () =>
        Array.from({ length: 3 + next(5) }, () => ({ x: next(9) * 1000, y: next(9) * 1000 })),
      );
      const sides = rings.flatMap((one) => one.map((from, i) => [from, nextIn(one, i)] as const));
      const points = Array.from({ length: 40 }, () => ({
        x: next(8000) + 0.3,
        y: next(8000) + 0.7,
      }));
      // A crossing is moved to a whole place, which turns the sides it is on a little.
      const clear = points.filter((at) => sides.every(([a, b]) => offEdge(at, a, b) > 2));
      for (const isHeld of [atAll, byTurns, toTheRight]) {
        const round = ringsRound(rings, isHeld);
        for (const at of clear) {
          expect(windingAt(at, round)).toBe(isHeld(windingAt(at, rings)) ? 1 : 0);
          told += 1;
        }
        for (const one of round) {
          const [top] = one;
          expect(one.every(({ x, y }) => y > top!.y || (y === top!.y && x >= top!.x))).toBe(true);
          expect(
            one.every(({ x, y }, i) => offEdge({ x, y }, nextIn(one, i), nextIn(one, i)) > 0),
          ).toBe(true);
        }
        const tops = round.map(([top]) => top!);
        expect(tops.toSorted((p, q) => q.y - p.y || q.x - p.x)).toEqual(tops);
      }
    }
    expect(told).toBeGreaterThan(30000);
  });
});
