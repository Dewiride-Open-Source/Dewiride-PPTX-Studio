/**
 * What PowerPoint's PNG export makes of a figure, to the pixel (C12, `corpus/ground-truth/table-pixels/`).
 *
 * A corner is kept to the nearest 1/256 of a pixel and then to the sixteenth at or past it, a curve is
 * cut into chords from its kept control points, and a pixel is weighed by the samples a figure covers.
 * Lengths here are pixels of the export.
 */

/** A stretch of the export, 255 where nothing is painted. */
export interface Picture {
  readonly left: number;
  readonly top: number;
  readonly width: number;
  readonly height: number;
  readonly grey: Float64Array;
}

/** Corners in order, in pixels. */
export type Polygon = readonly (readonly [x: number, y: number])[];

/** What is counted of a pixel: samples in a grid, `inset` of a sample from its corner. */
export interface Sampling {
  readonly across: number;
  readonly down: number;
  readonly inset: number;
}

/** The export's own: 8 across by 4 down, counted from the pixel's corner. */
export const EXPORT_SAMPLING: Sampling = { across: 8, down: 4, inset: 0 };

export function blankPicture(left: number, top: number, right: number, bottom: number): Picture {
  const [width, height] = [right - left, bottom - top];
  return { left, top, width, height, grey: new Float64Array(width * height).fill(255) };
}

/**
 * How fine a coordinate is before it is put on a sixteenth, in parts of a pixel (C12, `corner`).
 */
export const FINE = 256;

/** How a coordinate is kept. */
export type Keep = (v: number) => number;

/** A coordinate as the export keeps it. */
export const kept: Keep = (v) => Math.ceil(Math.round(v * FINE) / (FINE / 16)) / 16;

/**
 * How many single-precision steps from where its keeping turns a coordinate is told apart from (ADR
 * 0070).
 */
const CLEAR = 8;
/** The step between single-precision numbers at `v`. */
const step = (v: number): number => (v === 0 ? 0 : 2 ** (Math.floor(Math.log2(Math.abs(v))) - 23));

/**
 * Whether a coordinate lies too near where its keeping turns to say which way the export keeps it.
 */
export const turnsNear = (v: number, keep: Keep = kept): boolean =>
  keep(v - CLEAR * step(v)) !== keep(v + CLEAR * step(v));

/** The coordinates `build` keeps that lie too near where their keeping turns. */
export function unclearIn(build: (keep: Keep) => void): number[] {
  const near = new Set<number>();
  build((v) => {
    if (turnsNear(v)) near.add(v);
    return kept(v);
  });
  return [...near];
}

/**
 * The least `off` comes to with each of `unclear` kept one way or the other: turned singly, for as
 * long as that lessens it.
 */
export function leastEitherWay(unclear: readonly number[], off: (keep: Keep) => number): number {
  const turned = new Set<number>();
  const keep: Keep = (v) => {
    if (!turned.has(v)) return kept(v);
    const under = Math.floor(v * 16) / 16;
    return kept(v) === under ? under + 1 / 16 : under;
  };
  const turn = (v: number): void => {
    if (!turned.delete(v)) turned.add(v);
  };
  let least = off(keep);
  for (let before = Infinity; least > 0 && least < before;) {
    before = least;
    for (const v of unclear) {
      turn(v);
      const now = off(keep);
      if (now < least) least = now;
      else turn(v);
    }
  }
  return least;
}

type Corner = readonly [x: number, y: number];
/** A cubic curve: its start, its two control points and its end. */
export type Curve = readonly [Corner, Corner, Corner, Corner];

/** The ends of the chords a curve is cut into, past its start. */
export type Chords = (curve: Curve) => Polygon;
/** Whether a curve is near enough to its chord to be drawn as one. */
export type Flat = (curve: Curve) => boolean;
/** How far a curve may bend at a control point and be flat, on either axis (C13, `curve`). */
const BEND = 0.25;
/** How far along its tangents the control points of a quarter turn lie, in radii. */
const QUARTER_TURN = (4 / 3) * (Math.SQRT2 - 1);

const midway = (a: Corner, b: Corner): Corner => [(a[0] + b[0]) / 2, (a[1] + b[1]) / 2];

/**
 * The bend at the middle of three points: their second difference, on the axis it is the greater
 * on.
 */
const bend = (a: Corner, b: Corner, c: Corner): number =>
  Math.max(Math.abs(a[0] - 2 * b[0] + c[0]), Math.abs(a[1] - 2 * b[1] + c[1]));

/** What the export draws as a chord. */
export const bendsLittle: Flat = ([from, near, far, to]) =>
  Math.max(bend(from, near, far), bend(near, far, to)) <= BEND;

/** A chord's end as the export keeps it. */
export const keptEnd: Keep = (v) => Math.floor(v * 16 + 0.5) / 16;

/** Where a curve is cut, and its end. */
function cuts(curve: Curve, flat: Flat): Corner[] {
  const [from, near, far, to] = curve;
  if (flat(curve)) return [to];
  const [a, b, c] = [midway(from, near), midway(near, far), midway(far, to)];
  const [d, e] = [midway(a, b), midway(b, c)];
  const middle = midway(d, e);
  return [...cuts([from, a, d, middle], flat), ...cuts([middle, e, c, to], flat)];
}

/** A curve halved until every part of it is flat, with their ends kept as `end` does. */
export const halvedUntil =
  (flat: Flat, end: Keep = keptEnd): Chords =>
  (curve) =>
    cuts(curve, flat).map(([x, y]) => [end(x), end(y)]);

/** One axis of a curve that is gone along in steps, in sixteenths of a pixel. */
interface Steps {
  at: number;
  /** How far the next step goes. */
  by: number;
  /** Six times how far it bends at the start and at the end of that step. */
  start: number;
  end: number;
}

/**
 * A curve gone along in steps, halved where one bends too far and doubled where two would not: that is
 * `halvedUntil` it bends little, but for a halved step's length, cut down to whole parts of a sixteenth.
 */
export const steppedBy =
  (parts: number): Chords =>
  (curve) => {
    const cutDown = (v: number): number => Math.floor(v * parts) / parts;
    const axes = ([0, 1] as const).map((axis): Steps => {
      const on = (corner: Corner): number => corner[axis] * 16;
      const [from, near, far, to] = curve.map(on) as [number, number, number, number];
      const [start, end] = [6 * (from - 2 * near + far), 6 * (near - 2 * far + to)];
      return { at: from, by: to - from, start, end };
    });
    const most = 6 * BEND * 16;
    const ends: Corner[] = [];
    for (let left = 1; left > 0; left--) {
      while (axes.some(({ start, end }) => Math.max(Math.abs(start), Math.abs(end)) > most)) {
        for (const axis of axes) {
          axis.end = (axis.end + axis.start) / 8;
          axis.start /= 4;
          axis.by = cutDown((axis.by - cutDown(axis.end)) / 2);
        }
        left *= 2;
      }
      const joins = ({ start, end }: Steps): boolean =>
        4 * Math.max(Math.abs(start), Math.abs(2 * end - start)) <= most;
      while (left % 2 === 0 && axes.every(joins)) {
        for (const axis of axes) {
          axis.by += axis.by + axis.end;
          axis.start *= 4;
          axis.end = 8 * axis.end - axis.start;
        }
        left /= 2;
      }
      for (const axis of axes) {
        const { by, start, end } = axis;
        axis.at += by;
        axis.by = by + end;
        axis.start = end;
        axis.end = 2 * end - start;
      }
      const [x = NaN, y = NaN] = axes.map(({ at }) => keptEnd(at / 16));
      ends.push([x, y]);
    }
    return ends;
  };

/** The export's own chords (C13, `steps`). */
export const EXPORT_CHORDS: Chords = steppedBy(1024);

/**
 * A quarter of an ellipse about `middle` between the ends of two of its axes, as the export's
 * chords: one curve whose control points are kept.
 */
export function quarterTurn(
  middle: Corner,
  from: Corner,
  to: Corner,
  keep: Keep,
  chords = EXPORT_CHORDS,
): Polygon {
  const on = ([x, y]: Corner, [ax, ay]: Corner, by: number): Corner => [
    keep(x + (ax - middle[0]) * by),
    keep(y + (ay - middle[1]) * by),
  ];
  const start = on(from, to, 0);
  const curve: Curve = [
    start,
    on(from, to, QUARTER_TURN),
    on(to, from, QUARTER_TURN),
    on(to, from, 0),
  ];
  return [start, ...chords(curve)];
}

/** The angles a turn from one angle by another is cut into curves at, its two ends among them. */
export type Cut = (from: number, by: number) => readonly number[];

const QUARTER = Math.PI / 2;
const quartersIn = (by: number): number => Math.max(1, Math.ceil(Math.abs(by) / QUARTER - 1e-9));

/** Where the export cuts a round join or cap: into the fewest equal parts (C13, `rounds`). */
export const equally: Cut = (from, by) => {
  const parts = quartersIn(by);
  return Array.from({ length: parts + 1 }, (_, i) => from + (by * i) / parts);
};

/** Where it cuts an arc: into quarters, and what is left of it (C15, `arcs`). */
export const inQuarters: Cut = (from, by) => [
  ...Array.from({ length: quartersIn(by) }, (_, i) => from + i * QUARTER * Math.sign(by)),
  from + by,
];

/** Where a turn meets the axes of its circle. */
export const atAxes: Cut = (from, by) => {
  const [low, high] = [Math.min(from, from + by), Math.max(from, from + by)];
  const first = Math.floor(low / QUARTER + 1e-9) + 1;
  const count = Math.max(0, Math.ceil(high / QUARTER - 1e-9) - first);
  const met = Array.from({ length: count }, (_, i) => (first + i) * QUARTER);
  return [from, ...(by < 0 ? met.toReversed() : met), from + by];
};

/** A curve about `at` from one angle to another, no more than a quarter away. */
export function arcAbout(
  at: Corner,
  [rx, ry]: readonly [across: number, down: number],
  [from, to]: readonly [from: number, to: number],
): Curve {
  const handle = (4 / 3) * Math.tan((to - from) / 4);
  const on = (angle: number, ahead: number): Corner => [
    at[0] + (Math.cos(angle) - Math.sin(angle) * ahead) * rx,
    at[1] + (Math.sin(angle) + Math.cos(angle) * ahead) * ry,
  ];
  return [on(from, 0), on(from, handle), on(to, -handle), on(to, 0)];
}

/** A turn about `at` from one angle by another, by the chords of the curves it is cut into. */
export function turn(
  at: Corner,
  radius: number,
  [from, by]: readonly [from: number, by: number],
  keep: Keep,
  chords = EXPORT_CHORDS,
  cut = equally,
): Polygon {
  const angles = cut(from, by);
  const curves = angles.slice(1).map((to, i) => {
    const curve = arcAbout(at, [radius, radius], [angles[i] ?? to, to]);
    return curve.map(([x, y]): Corner => [keep(x), keep(y)]) as [Corner, Corner, Corner, Corner];
  });
  return [...curves.slice(0, 1).map(([start]) => start), ...curves.flatMap(chords)];
}

/** Half a turn about `at`, bulging the way `facing` points. */
export const halfTurn = (
  at: Corner,
  facing: number,
  radius: number,
  keep: Keep,
  chords?: Chords,
): Polygon => turn(at, radius, [facing - Math.PI / 2, Math.PI], keep, chords);

/** How a line's end is drawn. */
export type Cap = 'flat' | 'sq' | 'rnd';
export type Join = 'round' | 'bevel' | 'miter';

/** The least cosine of a turn that a pen with a round join takes as no corner (C13, `slight`). */
const SLIGHT = 0.99;
/** Whether both sides of a pen go straight on round a turn, in radians, under a join. */
export const goesStraightOn = (join: Join, turned: number): boolean =>
  join === 'round' && Math.cos(turned) >= SLIGHT;

/** A pen that is as wide to either side of a line as it says. */
export interface Band {
  /** Whether the line goes on from its last point to its first. */
  readonly closed: boolean;
  readonly sides: readonly [left: number, right: number];
  readonly caps: readonly [start: Cap, end: Cap];
  /** How far a square cap goes. */
  readonly past: number;
  readonly join: Join;
  /** Round which turns both its sides go straight on, whatever its join. */
  readonly slight: (turned: number) => boolean;
  /** Whether its sides go straight across where the line doubles back, or are joined as any two. */
  readonly doubled: 'across' | 'joined';
  /** Where a round join is cut. */
  readonly cut: Cut;
}

/** One straight stretch of a line. */
export interface Leg {
  readonly from: Corner;
  readonly to: Corner;
  /** The way it runs. */
  readonly angle: number;
}

/** A line's legs, and the one that closes it where it is closed. */
export const legsOf = (points: Polygon, closed: boolean): readonly Leg[] =>
  [...points.slice(1), ...(closed ? points.slice(0, 1) : [])].map((to, i) => {
    const from = points[i] ?? [NaN, NaN];
    return { from, to, angle: Math.atan2(to[1] - from[1], to[0] - from[0]) };
  });

const onwards = ([x, y]: Corner, angle: number, by: number): Corner => [
  x + Math.cos(angle) * by,
  y + Math.sin(angle) * by,
];

/**
 * The outline of a pen along a line: down its right side, round its end where it has one, and up
 * its left one.
 */
export function bandOutline(
  points: Polygon,
  { closed, sides, caps, past, join, slight, doubled, cut }: Band,
  keep: Keep,
  chords: Chords,
): Polygon {
  const [left, right] = sides;
  const quarter = Math.PI / 2;
  const radius = (left + right) / 2;

  /** One side of the line, `legs` as that side is walked: up the left one the last is the first. */
  const sideOf = (legs: readonly Leg[], by: number, isLeft: boolean): Polygon =>
    legs.flatMap(({ from, to, angle }, i): Polygon => {
      const next = legs[i + 1] ?? (closed ? legs[0] : undefined);
      const begun = i === 0 && !closed ? [onwards(from, angle + quarter, by)] : [];
      const own = onwards(to, angle + quarter, by);
      if (next === undefined) return [...begun, own];
      const doublesBack = Math.cos(next.angle - angle) < -1 + 1e-12;
      const turned = doublesBack
        ? { across: Math.PI, joined: -Math.PI }[doubled]
        : Math.atan2(Math.sin(next.angle - angle), Math.cos(next.angle - angle));
      const other = onwards(to, next.angle + quarter, by);
      // It goes on from beside the end of the leg the line came along.
      if (slight(turned)) return [...begun, isLeft ? other : own];
      // A line that turns left opens a gap on its right.
      if (turned >= 0 || join === 'bevel') return [...begun, own, other];
      if (join === 'round') {
        return [...begun, ...turn(to, by, [angle + quarter, turned], keep, chords, cut)];
      }
      return [...begun, onwards(to, angle + quarter + turned / 2, by / Math.cos(turned / 2))];
    });
  const capOf = (cap: Cap, end: Polygon, angle: number): Polygon => {
    const [a, b] = end;
    if (cap !== 'rnd' || !a || !b) return [];
    return turn(midway(a, b), radius, [angle + quarter, -Math.PI], keep, chords);
  };

  const legs = legsOf(points, closed).map((leg, i, all): Leg => ({
    ...leg,
    from: i === 0 && caps[0] === 'sq' ? onwards(leg.from, leg.angle, -past) : leg.from,
    to: i === all.length - 1 && caps[1] === 'sq' ? onwards(leg.to, leg.angle, past) : leg.to,
  }));
  const back = legs
    .toReversed()
    .map(({ from, to, angle }): Leg => ({ from: to, to: from, angle: angle + Math.PI }));
  const [down, up] = [sideOf(legs, right, false), sideOf(back, left, true)];
  const [first, last] = [legs[0], legs.at(-1)];
  if (!first || !last) return [];
  // Each side is a round of its own, and the way from one to the other and back has nothing in it.
  if (closed) return [...down, ...down.slice(0, 1), ...up, ...up.slice(0, 1)];
  return [
    ...down,
    ...capOf(caps[1], [...down.slice(-1), ...up.slice(0, 1)], last.angle),
    ...up,
    ...capOf(caps[0], [...up.slice(-1), ...down.slice(0, 1)], first.angle + Math.PI),
  ];
}

/** Where a level line is inside a polygon, from the left: wherever its edges wind about it. */
function crossings(polygon: Polygon, y: number): [number, number][] {
  const edges: { readonly x: number; readonly way: number }[] = [];
  polygon.forEach(([ax, ay], i) => {
    const [bx, by] = polygon[(i + 1) % polygon.length] ?? [ax, ay];
    if (ay <= y === by <= y) return;
    edges.push({ x: ax + ((bx - ax) * (y - ay)) / (by - ay), way: by > ay ? 1 : -1 });
  });
  const inside: [number, number][] = [];
  let [winding, from] = [0, 0];
  for (const { x, way } of edges.sort((a, b) => a.x - b.x)) {
    if (winding === 0) from = x;
    winding += way;
    if (winding === 0) inside.push([from, x]);
  }
  return inside;
}

/** Stretches of a line as few that do not meet, from the left. */
function merged(stretches: readonly (readonly [number, number])[]): readonly [number, number][] {
  const out: [number, number][] = [];
  for (const [from, to] of stretches.toSorted(([a], [b]) => a - b)) {
    const last = out.at(-1);
    if (last !== undefined && from <= last[1]) last[1] = Math.max(last[1], to);
    else out.push([from, to]);
  }
  return out;
}

/** The share of each pixel that lies in any of some polygons, by its place in the picture. */
export function* covered(
  polygons: readonly Polygon[],
  page: Picture,
  { across, down, inset }: Sampling = EXPORT_SAMPLING,
): Generator<readonly [index: number, share: number]> {
  const xs = polygons.flatMap((polygon) => polygon.map(([x]) => x));
  const ys = polygons.flatMap((polygon) => polygon.map(([, y]) => y));
  const [first, last] = [
    Math.max(Math.floor(Math.min(...xs)), page.left),
    Math.min(Math.ceil(Math.max(...xs)), page.left + page.width),
  ];
  const [top, bottom] = [
    Math.max(Math.floor(Math.min(...ys)), page.top),
    Math.min(Math.ceil(Math.max(...ys)), page.top + page.height),
  ];
  for (let y = top; y < bottom; y++) {
    const counts = new Float64Array(Math.max(0, last - first));
    for (let j = 0; j < down; j++) {
      const level = y + (j + inset) / down;
      for (const [from, to] of merged(polygons.flatMap((polygon) => crossings(polygon, level)))) {
        // The samples in [from, to), counted along the whole line.
        const [a, z] = [from, to].map((v) => Math.ceil(v * across - inset)) as [number, number];
        for (
          let x = Math.max(first, Math.floor(a / across));
          x < Math.min(last, Math.ceil(z / across));
          x++
        ) {
          counts[x - first] =
            (counts[x - first] ?? 0) + Math.min(z, (x + 1) * across) - Math.max(a, x * across);
        }
      }
    }
    for (let i = 0; i < counts.length; i++) {
      const count = counts[i] ?? 0;
      if (count > 0) {
        yield [(y - page.top) * page.width + first + i - page.left, count / (across * down)];
      }
    }
  }
}

/** What a figure is painted with: a grey, and how much it hides of what is under it. */
export interface Ink {
  readonly level: number;
  readonly alpha: number;
}
export const BLACK: Ink = { level: 0, alpha: 1 };

/**
 * An ink over what is there, by the share of each pixel it covers: figures drawn together are one.
 */
export function paint(
  page: Picture,
  together: readonly Polygon[],
  { level, alpha }: Ink = BLACK,
  sampling: Sampling = EXPORT_SAMPLING,
): void {
  for (const [i, share] of covered(together, page, sampling)) {
    const hidden = share * alpha;
    page.grey[i] = (page.grey[i] ?? 0) * (1 - hidden) + level * hidden;
  }
}
