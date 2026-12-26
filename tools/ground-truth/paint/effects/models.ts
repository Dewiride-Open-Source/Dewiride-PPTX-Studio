/** What each reading of C16's questions says is painted, to be held against what PowerPoint paints. */

import { GROWTHS, LEFT, movedBox } from './growth.ts';
import {
  DRAWINGS,
  INNER,
  MIST,
  PATH_LINE,
  RIM,
  THROWN,
  type Drawing,
  type Inner,
  type PathOf,
  type Probe,
  type Question,
} from './probes.ts';

/** Points from the drawing's corner. */
export type Box = readonly [left: number, top: number, right: number, bottom: number];

/** The rectangle a drawing is seen in under effects by their names, or its red fills alone. */
export type Seen = (drawing: string, under: readonly string[], isRed?: boolean) => Box | null;

const drawingOf = ({ drawing }: Probe): Drawing => {
  const drawn = DRAWINGS[drawing];
  if (drawn === undefined) throw new Error(`no drawing ${drawing}`);
  return drawn;
};
const some = (box: Box | null): Box => {
  if (box === null) throw new Error('nothing is painted');
  return box;
};

const grown = ([left, top, right, bottom]: Box, by: number): Box => [
  left - by,
  top - by,
  right + by,
  bottom + by,
];
const thrown = ([left, top, right, bottom]: Box): Box => [
  left + THROWN,
  top,
  right + THROWN,
  bottom,
];
function shared(one: Box, other: Box): Box | null {
  const [left, top] = [Math.max(one[0], other[0]), Math.max(one[1], other[1])];
  const [right, bottom] = [Math.min(one[2], other[2]), Math.min(one[3], other[3])];
  return left < right && top < bottom ? [left, top, right, bottom] : null;
}

const own = (probe: Probe): Box => [0, 0, ...drawingOf(probe).size];
const ink = ({ drawing }: Probe, seen: Seen): Box => some(seen(drawing, []));
/** How far past the side of a box an effect is seen: short of it for a soft edge. */
const reach = (seen: Seen, effect: string): number => -some(seen('box', [effect]))[0];

/* -------------------------------------------------------------------------- */
/* fills, lines and the shadow between them                                   */
/* -------------------------------------------------------------------------- */

/** Whether a point is in something, in points from the drawing's corner. */
type Within = (x: number, y: number) => boolean;

const inside =
  ([left, top, right, bottom]: Box): Within =>
  (x, y) =>
    x > left && x < right && y > top && y < bottom;

/** The rectangle round the part of a drawing's box that is in something: every edge is on a whole point. */
function extent(probe: Probe, isIn: Within): Box | null {
  const [, , width, height] = own(probe);
  let [left, top, right, bottom] = [Infinity, Infinity, -Infinity, -Infinity];
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      if (!isIn(x + 0.5, y + 0.5)) continue;
      [left, top] = [Math.min(left, x), Math.min(top, y)];
      [right, bottom] = [Math.max(right, x + 1), Math.max(bottom, y + 1)];
    }
  }
  return left > right ? null : [left, top, right, bottom];
}

const boxOfPath = ({ from }: PathOf, [, top, right, bottom]: Box): Box => [
  from === 'left' ? 0 : right / 2,
  top,
  right,
  bottom,
];

/** Where a fill is seen, with every line after all the fills or each after its own path's. */
function fillsOf(probe: Probe, isLinesLast: boolean): Within {
  const { hidden, paths } = drawingOf(probe);
  if (hidden === null) return () => false;
  if (paths === undefined) return inside(grown(own(probe), -hidden));
  const each = paths.map((path) => {
    const outline = boxOfPath(path, own(probe));
    const [past, short] = [PATH_LINE / 2, -PATH_LINE / 2].map((by) => inside(grown(outline, by)));
    const isLine: Within = (x, y) =>
      path.isLined && past?.(x, y) === true && short?.(x, y) !== true;
    return { isFill: inside(outline), isLine };
  });
  return (x, y) => {
    if (isLinesLast) {
      return each.some(({ isFill }) => isFill(x, y)) && !each.some(({ isLine }) => isLine(x, y));
    }
    // What was painted last is seen.
    const last = each.findLast(({ isFill, isLine }) => isFill(x, y) || isLine(x, y));
    return last !== undefined && !last.isLine(x, y);
  };
}

/** The part of a box along the side that is one way from its middle. */
const sideOf = ([left, top, right, bottom]: Box, { depth }: Inner, way: number): Box => [
  way === 0 ? right - depth : left,
  way === 90 ? bottom - depth : top,
  way === 180 ? left + depth : right,
  way === 270 ? top + depth : bottom,
];

const innerOf = ({ under }: Probe): Inner => {
  const inner = INNER[under[0] ?? ''];
  if (inner === undefined) throw new Error('no inner shadow');
  return inner;
};

/** Where an inner shadow of each of `boxes` is seen on the fills, or all over what lets it through. */
function shadowOn(probe: Probe, boxes: readonly Box[], turned = 0): Box | null {
  const inner = innerOf(probe);
  const sides = boxes.map((box) => inside(sideOf(box, inner, (inner.way + turned) % 360)));
  const isSheer = drawingOf(probe).fill[1] < 1;
  const isFill = fillsOf(probe, true);
  return extent(probe, (x, y) => isFill(x, y) && (isSheer || sides.some((side) => side(x, y))));
}

/* -------------------------------------------------------------------------- */
/* where                                                                      */
/* -------------------------------------------------------------------------- */

/** Where a probe paints by one reading of its question, or `null` where it paints nothing. */
export type Reading = (probe: Probe, seen: Seen) => Box | null;

/** What an effect that reaches as far from everything as from a box reaches from. */
const reaching = (effect: string): Readonly<Record<string, Reading>> => ({
  ink: (probe, seen) => grown(ink(probe, seen), reach(seen, effect)),
  box: (probe, seen) => grown(own(probe), reach(seen, effect)),
});

/** How far past its middle an edge that is blurred by a radius of these is seen, in points. */
const reachOf = (...radii: readonly number[]): number => (SIGHT * Math.hypot(...radii)) / 3;
/** Where a Gaussian of deviation 1 has the 8 shades of 255 left that are read as painted. */
const SIGHT = 1.86;
const reachOfBoth = (): number => reachOf(RIM, MIST);

/** The first effect of two as it is seen alone. */
const first = ({ drawing, under }: Probe, seen: Seen): Box =>
  some(seen(drawing, [under[0] === 'blue' ? 'glow' : (under[0] ?? '')]));

/** Every reading of a question by its name, the rule first. */
export const WHERE: Readonly<
  Record<Exclude<Question, Colored>, Readonly<Record<string, Reading>>>
> = {
  thrown: {
    ink: (probe, seen) => thrown(ink(probe, seen)),
    box: (probe) => thrown(own(probe)),
  },
  inner: {
    fills: (probe, seen) =>
      drawingOf(probe).isWhole === true
        ? sideOf(ink(probe, seen), innerOf(probe), innerOf(probe).way)
        : shadowOn(probe, [own(probe)]),
    ink: (probe, seen) => sideOf(ink(probe, seen), innerOf(probe), innerOf(probe).way),
    overLines: (probe) => sideOf(own(probe), innerOf(probe), innerOf(probe).way),
    behind: (probe) => shadowOn(probe, [own(probe)], 180),
    eachPath: (probe) => {
      const paths = drawingOf(probe).paths ?? [{ from: 'left', isLined: false }];
      return shadowOn(
        probe,
        paths.map((path) => boxOfPath(path, own(probe))),
      );
    },
  },
  kept: {
    ink,
    box: own,
    uncut: (probe, seen) => grown(ink(probe, seen), reach(seen, 'grown')),
  },
  glow: reaching('glow'),
  grown: reaching('grown'),
  soft: reaching('soft'),
  order: {
    linesLast: (probe) => extent(probe, fillsOf(probe, true)),
    pathByPath: (probe) => extent(probe, fillsOf(probe, false)),
  },
  rim: {
    sharp: ({ drawing }, seen) =>
      shared(some(seen(drawing, [], true)), some(seen(drawing, ['soft']))),
    through: ({ drawing }, seen) => grown(some(seen(drawing, [], true)), reach(seen, 'soft')),
  },
  turn: {
    inTurn: (probe, seen) => {
      const [before, after] = [first(probe, seen), probe.under[1] ?? ''];
      if (after === 'thrown') return thrown(before);
      if (probe.under[0] === 'soft') return grown(before, reachOfBoth() - reachOf(RIM));
      if (after === 'grown') return grown(before, reach(seen, after));
      return shared(before, some(seen(probe.drawing, [after])));
    },
    apart: (probe, seen) => {
      const [before, after] = [probe.under[0], probe.under[1] ?? ''];
      if (after === 'thrown') return thrown(ink(probe, seen));
      return before === 'soft' ? seen(probe.drawing, [after]) : first(probe, seen);
    },
  },
  round: Object.fromEntries(
    Object.entries(GROWTHS).map(([name, growth]) => [
      name,
      (probe: Probe) => movedBox(drawingOf(probe), probe.under[0] ?? '', growth),
    ]),
  ),
  lit: {
    // What a glow is seen past, by how far the edge of all that is left is from where it was.
    allLeft: (probe, seen) =>
      grown(ink(probe, seen), reach(seen, 'glow') + (probe.under[0] === 'grown' ? MIST * LEFT : 0)),
    halfLeft: (probe, seen) =>
      grown(ink(probe, seen), reach(seen, 'glow') - (probe.under[0] === 'soft' ? RIM * LEFT : 0)),
    plain: (probe, seen) => grown(ink(probe, seen), reach(seen, 'glow')),
  },
};

/* -------------------------------------------------------------------------- */
/* how strong                                                                 */
/* -------------------------------------------------------------------------- */

/** The questions that colors answer, and not a rectangle. */
export type Colored = 'row' | 'through' | 'nowhere';

const ACROSS: readonly number[] = [2, 40, 55, 58, 61, 63, 64, 66, 69, 72, 78];
/** How far from its corner a drawing's colors are read, along its middle: in it, and in its shadow. */
export const SPOTS: Readonly<Record<Colored, readonly number[]>> = {
  row: ACROSS,
  through: [40, 40 + THROWN],
  nowhere: [40],
};

/** The share of a Gaussian of deviation 1 before `x` (Abramowitz and Stegun, 7.1.26). */
function before(x: number): number {
  const t = 1 / (1 + (0.3275911 * Math.abs(x)) / Math.SQRT2);
  const poly = [1.061405429, -1.453152027, 1.421413741, -0.284496736, 0.254829592];
  const tail = (t * poly.reduce((sum, a) => sum * t + a, 0) * Math.exp((-x * x) / 2)) / 2;
  return x > 0 ? 1 - tail : tail;
}

type Rgb = readonly [number, number, number];
const linear = (v: number): number =>
  v <= 10.31475 ? v / 3294.6 : ((v / 255 + 0.055) / 1.055) ** 2.4;
const written = (v: number): number =>
  v <= 0.0031308 ? v * 3294.6 : (1.055 * v ** (1 / 2.4) - 0.055) * 255;

/** The colors of a row through an inner shadow to the right, blurred by so much of its radius. */
export function rowOf(probe: Probe, perRadius: number, isLinear = false): readonly Rgb[] {
  const { size, fill } = drawingOf(probe);
  const [color, opacity] = fill;
  const filled = [0, 2, 4].map((at) => parseInt(color.slice(at, at + 2), 16));
  const { depth, blur, alpha } = innerOf(probe);
  const edge = size[0] - depth;
  const sigma = blur * perRadius;
  return ACROSS.map((spot): Rgb => {
    // A pixel is read at its middle, a quarter point on.
    const at = spot + 0.25 - edge;
    const hole = opacity * (1 - (sigma === 0 ? Number(at > 0) : before(at / sigma)));
    const shadow = alpha * opacity * (1 - hole);
    const [r = NaN, g = NaN, b = NaN] = filled.map((v, i) => {
      const [under, over] = isLinear
        ? [linear(v), linear(i === 0 ? 255 : 0)]
        : [v, i === 0 ? 255 : 0];
      const all = shadow + (1 - shadow) * opacity;
      const mixed = (shadow * over + (1 - shadow) * opacity * under) / all;
      return all * (isLinear ? written(mixed) : mixed) + (1 - all) * 255;
    });
    return [r, g, b];
  });
}

const over = (top: Rgb, alpha: number, under: Rgb): Rgb => {
  const [r, g, b] = [0, 1, 2].map((i) => alpha * (top[i] ?? NaN) + (1 - alpha) * (under[i] ?? NaN));
  return [r ?? NaN, g ?? NaN, b ?? NaN];
};
const [PAGE, REDDEST]: readonly [Rgb, Rgb] = [
  [255, 255, 255],
  [255, 0, 0],
];

/** The colors of a shape that can be seen through and of its shadow, by how strong what an effect paints is. */
function through(
  probe: Probe,
  strength: (effect: string, opacity: number) => number,
): readonly Rgb[] {
  const { fill } = drawingOf(probe);
  const [color, opacity] = fill;
  const [r = NaN, g = NaN, b = NaN] = [0, 2, 4].map((at) => parseInt(color.slice(at, at + 2), 16));
  const effect = probe.under[0] ?? '';
  const by = strength(effect, opacity);
  return [
    over(
      [r, g, b],
      effect === 'soft' ? opacity * by : opacity,
      effect === 'glow' ? over(REDDEST, by, PAGE) : PAGE,
    ),
    effect === 'thrown' ? over(REDDEST, by, PAGE) : PAGE,
  ];
}

/**
 * The color of a shape that can be seen through over an effect that reaches nowhere: a shadow as strong
 * as the shape, or none, and a glow that is the shape once more, a color of its own or nothing.
 */
function beneath(
  probe: Probe,
  isShadow: boolean,
  glow: Rgb | 'the shape' | null = 'the shape',
): readonly Rgb[] {
  const [color, opacity] = drawingOf(probe).fill;
  const [r = NaN, g = NaN, b = NaN] = [0, 2, 4].map((at) => parseInt(color.slice(at, at + 2), 16));
  const own: Rgb = [r, g, b];
  let under = PAGE;
  if (probe.under[0] === 'beneath') under = isShadow ? over(REDDEST, opacity, PAGE) : PAGE;
  else if (glow === 'the shape') under = over(own, opacity, PAGE);
  else if (glow !== null) under = glow;
  return [over(own, opacity, under)];
}

/** The colors at a probe's spots by one reading of its question. */
export const COLORS: Readonly<
  Record<Colored, Readonly<Record<string, (probe: Probe) => readonly Rgb[]>>>
> = {
  row: {
    third: (probe) => rowOf(probe, 1 / 3),
    half: (probe) => rowOf(probe, 1 / 2),
    whole: (probe) => rowOf(probe, 1),
    linearLight: (probe) => rowOf(probe, 1 / 3, true),
  },
  through: {
    shadowAsOpaque: (probe) => through(probe, (effect, by) => (effect === 'thrown' ? by : 1)),
    allAsOpaque: (probe) => through(probe, (_, by) => by),
    allWhole: (probe) => through(probe, () => 1),
  },
  nowhere: {
    glowIsTheShape: (probe) => beneath(probe, true),
    glowIsPainted: (probe) => beneath(probe, true, REDDEST),
    glowIsNothing: (probe) => beneath(probe, true, null),
    shadowIsNothing: (probe) => beneath(probe, false),
  },
};
