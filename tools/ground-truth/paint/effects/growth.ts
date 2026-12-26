/** Where a glow and a soft edge move the edge of a shape to by each reading of it, pixel by pixel. */

import type { Box } from './models.ts';
import { MOVES, type Drawing, type Point } from './probes.ts';

/** Pixels to the point, and the points of room round a drawing. */
const [SCALE, ROOM] = [2, 40];
/** A whole alpha, and the most of it that is not read as painted. */
const [WHOLE, UNSEEN] = [255, 8];

interface Grid {
  readonly width: number;
  readonly height: number;
  /** An alpha for every pixel, row by row. */
  readonly cells: Float64Array;
}
const like = ({ width, height }: Grid, cell: (x: number, y: number) => number): Grid => ({
  width,
  height,
  cells: Float64Array.from({ length: width * height }, (_, i) =>
    cell(i % width, Math.floor(i / width)),
  ),
});
const mapped = (grid: Grid, change: (alpha: number) => number): Grid => ({
  ...grid,
  cells: grid.cells.map(change),
});
const whole = (alpha: number): number => (alpha > 0 ? WHOLE : 0);
const rest = (alpha: number): number => WHOLE - alpha;

/** How much of each pixel a shape covers, by sixteen points of it. */
function covered([w, h]: Point, isIn: (x: number, y: number) => boolean): Grid {
  const [width, height] = [(w + 2 * ROOM) * SCALE, (h + 2 * ROOM) * SCALE];
  const spots = [0.125, 0.375, 0.625, 0.875];
  return like({ width, height, cells: new Float64Array() }, (x, y) => {
    const isInside = (dx: number, dy: number): boolean =>
      isIn((x + dx) / SCALE - ROOM, (y + dy) / SCALE - ROOM);
    const inside = spots.flatMap((dy) => spots.filter((dx) => isInside(dx, dy)));
    return Math.round((WHOLE * inside.length) / spots.length ** 2);
  });
}

/**
 * A grid blurred by a Gaussian of a third of a radius, in pixels: cut off at that radius, across and then
 * down, and each time held in whole alphas.
 */
function blurred(grid: Grid, radius: number): Grid {
  const weights = Array.from({ length: 2 * radius + 1 }, (_, i) =>
    Math.exp(-4.5 * (i / radius - 1) ** 2),
  );
  const all = weights.reduce((sum, weight) => sum + weight, 0);
  const along = (from: Grid, [dx, dy]: Point): Grid =>
    like(from, (x, y) => {
      let sum = 0;
      for (const [i, weight] of weights.entries()) {
        const [px, py] = [x + (i - radius) * dx, y + (i - radius) * dy];
        const isInside = px >= 0 && py >= 0 && px < from.width && py < from.height;
        if (isInside) sum += weight * (from.cells[py * from.width + px] ?? 0);
      }
      return Math.round(sum / all);
    });
  return along(along(grid, [1, 0]), [0, 1]);
}

/** Every pixel that a whole one is near enough to, by how far across that is so far down. */
function near(grid: Grid, radius: number, acrossAt: (down: number) => number): Grid {
  const { width, height, cells } = grid;
  // How far each pixel is from the next whole one in its row.
  const apart = new Float64Array(cells.length).fill(Infinity);
  for (let y = 0; y < height; y++) {
    for (const isAhead of [true, false]) {
      let last = Infinity;
      for (let i = 0; i < width; i++) {
        const at = y * width + (isAhead ? i : width - 1 - i);
        last = cells[at] === WHOLE ? 0 : last + 1;
        apart[at] = Math.min(apart[at] ?? Infinity, last);
      }
    }
  }
  return like(grid, (x, y) => {
    for (let down = -Math.floor(radius); down <= radius; down++) {
      const row = y + down;
      if (row < 0 || row >= height) continue;
      if ((apart[row * width + x] ?? Infinity) <= acrossAt(down)) return WHOLE;
    }
    return 0;
  });
}

/** How far a blur has anything left that an alpha can hold, per unit of its radius. */
export const LEFT = 0.906;

type Growth = (cover: Grid, radius: number) => Grid;

/** Every reading of how what a shape covers is grown by a radius in pixels, the rule first. */
export const GROWTHS: Readonly<Record<string, Growth>> = {
  /** Blurred, and whole wherever anything is left of it (ECMA-376 20.1.8.3). */
  cut: (cover, radius) => mapped(blurred(cover, radius), whole),
  disc: (cover, radius) => {
    const by = radius * LEFT;
    return near(cover, by, (down) => Math.sqrt(by * by - down * down));
  },
  square: (cover, radius) => near(cover, radius * LEFT, () => radius * LEFT),
};

/** The rectangle a shape is seen in under a glow or a soft edge, in points from its corner. */
export function movedBox({ size, isIn }: Drawing, effect: string, growth: Growth): Box | null {
  const move = MOVES[effect];
  if (isIn === undefined || move === undefined) throw new Error(`no edge moved by ${effect}`);
  const radius = move.radius * SCALE;
  const own = covered(size, isIn);
  const cover = mapped(own, whole);
  const moved = move.isOut
    ? growth(cover, radius)
    : mapped(growth(mapped(cover, rest), radius), rest);
  const mask = blurred(moved, radius).cells;
  let [left, top, right, bottom] = [Infinity, Infinity, -Infinity, -Infinity];
  for (const [i, shape] of own.cells.entries()) {
    const soft = mask[i] ?? 0;
    const ink = move.isOut ? shape + (rest(shape) * soft) / WHOLE : (shape * soft) / WHOLE;
    if (ink <= UNSEEN) continue;
    const [x, y] = [i % own.width, Math.floor(i / own.width)];
    [left, top] = [Math.min(left, x), Math.min(top, y)];
    [right, bottom] = [Math.max(right, x + 1), Math.max(bottom, y + 1)];
  }
  const from = (edge: number): number => edge / SCALE - ROOM;
  return left > right ? null : [from(left), from(top), from(right), from(bottom)];
}
