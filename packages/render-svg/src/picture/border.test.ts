/** How far a corner of a picture's border goes from the corner it is round. */

import type { PathSegment } from '@pptx-studio/geometry';
import { describe, expect, it } from 'vitest';

import { borderAlong } from './border.js';

/** A border's rings by their corners, for a path of straight sides under half a pen of 10,000. */
function ringsRound(...at: readonly (readonly [x: number, y: number])[]): (readonly number[])[][] {
  const path: PathSegment[] = [
    ...at.map(([x, y], i): PathSegment => ({ kind: i === 0 ? 'move' : 'line', to: { x, y } })),
    { kind: 'close' },
  ];
  const rings: number[][][] = [];
  for (const segment of borderAlong(path, 10000, ({ x, y }) => ({ x: x / 6350, y: y / 6350 }))) {
    if (segment.kind === 'move') rings.push([]);
    if (segment.kind !== 'close') rings.at(-1)?.push([segment.to.x, segment.to.y]);
  }
  return rings;
}

/** The border of an upright spire a million units high with its point at nought, by half its base. */
const spire = (half: number): readonly (readonly number[])[] =>
  ringsRound([0, 0], [half, 1000000], [-half, 1000000])[0] ?? [];

describe("a corner of a picture's border", () => {
  it('is a point no further than eight halves of the pen from the corner it is round', () => {
    // Half the spire's angle is one whose sine is an eighth at a half base of 125,988.
    const pointed = spire(126100);
    expect(pointed).toHaveLength(3);
    expect(pointed[0]?.[0]).toBe(0);
    expect(pointed[0]?.[1]).toBeCloseTo(-79930, -1);
  });

  it('is one of each side where that is further off, eight halves of the pen from it', () => {
    for (const half of [125800, 60000, 30000]) {
      const [left = [], right = [], ...foot] = spire(half);
      expect(foot, String(half)).toHaveLength(2);
      for (const at of [left, right]) expect(Math.hypot(...at)).toBeCloseTo(80000, -1);
      expect(right).toEqual([-(left[0] ?? NaN), left[1]]);
      // Each goes on along its own side, half the pen from it.
      const slant = Math.hypot(half, 1000000);
      expect(((left[0] ?? NaN) * -1000000 - (left[1] ?? NaN) * half) / slant).toBeCloseTo(
        10000,
        -1,
      );
    }
  });

  it('goes on straight where a run has a point twice, or one next to it', () => {
    const box = [
      [0, 0],
      [500000, 0],
      [500000, 300000],
      [0, 300000],
    ] as const;
    const plain = ringsRound(...box);
    expect(plain).toEqual([
      [
        [-10000, -10000],
        [510000, -10000],
        [510000, 310000],
        [-10000, 310000],
      ],
    ]);
    expect(ringsRound(box[0], box[0], box[1], [500000, 1], box[2], box[3])).toEqual(plain);
    expect(ringsRound(...box, [0, 1])).toEqual(plain);
  });
});
