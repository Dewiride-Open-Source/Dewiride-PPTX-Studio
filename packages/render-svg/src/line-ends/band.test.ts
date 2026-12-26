/** The band an inset pen fills of a line, by the points the browser finds in it; ADR 0071. */

import { pathData, type Point } from '@pptx-studio/geometry';
import { describe, expect, it } from 'vitest';

import { bandAlong, type BandPen } from './band.js';

const at = (x: number, y: number): Point => ({ x: x * 1000, y: y * 1000 });
type Join = BandPen['join'];
const join = (kind: Join['kind'], limit = 8): Join => ({ kind, limit });

const PEN: BandPen = { width: 10_000, cap: 'flat', join: join('miter') };

/** Whether a band covers a point, as a browser fills it. */
function covering(line: readonly Point[], closed: boolean, pen: Partial<BandPen> = {}) {
  const context = new OffscreenCanvas(1, 1).getContext('2d');
  if (context === null) throw new Error('no 2d context');
  const path = new Path2D(pathData(bandAlong(line, closed, { ...PEN, ...pen })));
  return (x: number, y: number): boolean => context.isPointInPath(path, x * 1000, y * 1000);
}

describe('the band of a straight line', () => {
  it('is its own width to the right of the way it runs, and nothing to the left', () => {
    const covers = covering([at(0, 0), at(100, 0)], false);
    expect([covers(50, 0.1), covers(50, 9.9)]).toEqual([true, true]);
    expect([covers(50, -0.1), covers(50, 10.1)]).toEqual([false, false]);
    const back = covering([at(100, 0), at(0, 0)], false);
    expect([back(50, -0.1), back(50, -9.9)]).toEqual([true, true]);
    expect([back(50, 0.1), back(50, -10.1)]).toEqual([false, false]);
  });

  it('ends flat, or in half a disc across it', () => {
    const line = [at(0, 0), at(100, 0)];
    const [flat, round] = [covering(line, false), covering(line, false, { cap: 'round' })];
    for (const [end, out] of [
      [0, -1],
      [100, 1],
    ] as const) {
      expect(flat(end - out * 0.1, 5)).toBe(true);
      expect(flat(end + out * 0.1, 5)).toBe(false);
      expect(round(end + out * 4.9, 5)).toBe(true);
      expect(round(end + out * 5.1, 5)).toBe(false);
      // A disc and no box: four on and four across is out of a radius of five.
      expect(round(end + out * 4, 1)).toBe(false);
      expect(round(end + out * 3, 2)).toBe(true);
    }
  });

  it('is nothing where the line is a point', () => {
    expect(bandAlong([at(1, 1)], false, PEN)).toEqual([]);
    expect(bandAlong([], false, PEN)).toEqual([]);
    expect(bandAlong([at(1, 1), at(1, 1)], true, PEN)).toEqual([]);
  });
});

describe('the band at a corner', () => {
  const right = [at(0, 0), at(100, 0), at(100, 100)];
  const left = [at(0, 0), at(100, 0), at(100, -100)];

  it('lies within a turn to the right, whatever the join', () => {
    for (const kind of ['miter', 'bevel', 'round'] as const) {
      const covers = covering(right, false, { join: join(kind) });
      expect([covers(95, 5), covers(99.9, 0.1), covers(90.1, 50), covers(50, 9.9)]).toEqual([
        true,
        true,
        true,
        true,
      ]);
      expect([covers(89.9, 10.1), covers(100.1, 5), covers(95, -0.1)]).toEqual([
        false,
        false,
        false,
      ]);
    }
  });

  it('fills the gap of a turn to the left as its join says', () => {
    const [miter, bevel, round] = (['miter', 'bevel', 'round'] as const).map((kind) =>
      covering(left, false, { join: join(kind) }),
    );
    for (const covers of [miter, bevel, round]) {
      expect([covers?.(50, 5), covers?.(105, -50), covers?.(104, 4)]).toEqual([true, true, true]);
      expect([covers?.(99, -5), covers?.(50, -0.1)]).toEqual([false, false]);
    }
    // The corner of the box, 14.1 from the line's; the arc, 10 from it; the chord, 7.1.
    expect([miter?.(109.9, 9.9), bevel?.(109.9, 9.9), round?.(109.9, 9.9)]).toEqual([
      true,
      false,
      false,
    ]);
    expect([miter?.(107, 7), bevel?.(107, 7), round?.(107, 7)]).toEqual([true, false, true]);
    expect([miter?.(107.2, 7.2), bevel?.(105.1, 5.1), round?.(107.2, 7.2)]).toEqual([
      true,
      false,
      false,
    ]);
    expect(bevel?.(104.9, 4.9)).toBe(true);
  });

  it('bevels a mitre past its limit, which is so many widths of the band', () => {
    // A right angle's mitre is the square root of two long.
    for (const limit of [1.42, 1 / Math.cos(Math.PI / 4)]) {
      expect(covering(left, false, { join: join('miter', limit) })(109, 9)).toBe(true);
    }
    const limited = covering(left, false, { join: join('miter', 1.41) });
    expect([limited(109, 9), limited(104, 4)]).toEqual([false, true]);
  });

  it('goes straight across to its other side where the line doubles back', () => {
    for (const kind of ['miter', 'bevel', 'round'] as const) {
      for (const closed of [false, true]) {
        const covers = covering([at(0, 0), at(100, 0), at(0, 0)], closed, { join: join(kind) });
        expect([covers(0.1, 9), covers(0.1, -9), covers(99.9, 9), covers(99.9, -9)]).toEqual([
          true,
          true,
          true,
          true,
        ]);
        expect([covers(-0.1, 1), covers(-0.1, -1), covers(100.1, 1), covers(100.1, -1)]).toEqual([
          false,
          false,
          false,
          false,
        ]);
      }
    }
  });

  /** What the far side has at the corner of a line that turns so many degrees to the right. */
  const cornerAt = (degrees: number, kind: Join['kind']) => {
    const angle = (degrees * Math.PI) / 180;
    const on = at(100 + 100 * Math.cos(angle), 100 * Math.sin(angle));
    // Past the first point, and before the last and the three of the near side.
    return bandAlong([at(0, 0), at(100, 0), on], false, { ...PEN, join: join(kind) }).slice(1, -5);
  };
  /** Beside the end of the first leg. */
  const OWN = { kind: 'line', to: at(100, 10) };

  it('goes on from the leg it came along where a round join hardly turns', () => {
    // The cosine of 8.11 degrees is 0.99 (C13, `slight`).
    for (const degrees of [1, 8.1, -8.1]) expect(cornerAt(degrees, 'round')).toEqual([OWN]);
    expect(cornerAt(8.12, 'round').map(({ kind }) => kind)).toEqual(['line', 'line']);
    expect(cornerAt(-8.12, 'round').map(({ kind }) => kind)).toEqual(['line', 'cubic']);
    for (const degrees of [8.12, -8.12]) expect(cornerAt(degrees, 'round')[0]).toEqual(OWN);
  });

  it('has both its sides there under any other, but for a mitre round the outside', () => {
    for (const degrees of [1, -1]) expect(cornerAt(degrees, 'bevel')).toHaveLength(2);
    expect(cornerAt(1, 'miter')).toHaveLength(2);
    expect(cornerAt(-1, 'miter')).toHaveLength(1);
    expect(cornerAt(-1, 'miter')).not.toEqual([OWN]);
  });
});

describe('the band of an outline', () => {
  const box = [at(0, 0), at(100, 0), at(100, 60), at(0, 60)];

  it('lies inside one that goes round to the right, and outside any other', () => {
    const inside = covering(box, true);
    expect([inside(5, 5), inside(50, 9.9), inside(95, 55), inside(0.1, 30)]).toEqual([
      true,
      true,
      true,
      true,
    ]);
    expect([inside(50, 10.1), inside(50, 30), inside(-0.1, 30), inside(50, 60.1)]).toEqual([
      false,
      false,
      false,
      false,
    ]);
    const outside = covering(box.toReversed(), true);
    expect([outside(-5, 30), outside(50, -9.9), outside(-9.9, -9.9)]).toEqual([true, true, true]);
    expect([outside(0.1, 30), outside(50, 30), outside(50, -10.1)]).toEqual([false, false, false]);
  });

  it('is the same with its start said again at its end', () => {
    expect(bandAlong([...box, at(0, 0)], true, PEN)).toEqual(bandAlong(box, true, PEN));
    // Of an open line the last corner is one more leg.
    expect(bandAlong([...box, at(0, 0)], false, PEN)).not.toEqual(bandAlong(box, false, PEN));
  });
});
