/**
 * The rule each of C15's questions is about, and the other readings it is scored against (ADR 0071).
 *
 * Lengths are points from the picture's corner.
 */

import {
  getPreset,
  resolveGeometry,
  type PathSegment,
} from '../../../../packages/geometry/dist/index.js';
import { ringsRound } from '../../../../packages/render-svg/src/picture/rings.ts';
import {
  arcAbout,
  atAxes,
  bendsLittle,
  equally,
  halvedUntil,
  inQuarters,
  type Curve,
  type Cut,
} from '../../lib/raster.ts';
import { EMU_PER_POINT, type Point, type Probe, type Question, type Run } from './probes.ts';

export interface Rules {
  /** The pen is half its width off the path; or on it, as any other shape's; or all of its width off. */
  readonly presets: 'halfOff' | 'on' | 'allOff';
  /**
   * A path holds what is inside an odd number of its closed runs; or what they go round more one way than
   * the other; or nothing, and has a border along its line alone.
   */
  readonly held: 'odd' | 'wound' | 'nothing';
  /** What the border goes round is widened to both sides of its path's lines; or only out of what it holds. */
  readonly sides: 'both' | 'out';
  /**
   * On the inside of a corner the side of what is widened goes straight from where one leg's ends to where
   * the next one's begins; or by the corner itself; or from where the two cross.
   */
  readonly inner: 'straight' | 'byCorner' | 'crossing';
  /**
   * On the outside the two sides go on to where they meet, or each to a point eight halves of the pen from
   * the corner if that is nearer; or are cut there straight across the corner; or then do not go on; or
   * always meet; or go round.
   */
  readonly outer: 'eachToEight' | 'acrossAtEight' | 'bevelled' | 'uncut' | 'round';
  /** An open run that ends where it began has no ends, and holds nothing; or has two; or is a closed one. */
  readonly returned: 'endless' | 'ended' | 'closed';
  /**
   * An arc is cut into curves of a quarter of its ellipse's circle from where it begins, the rest last; or
   * into the fewest equal ones; or either by the angle of its rays; or where it meets its ellipse's axes.
   */
  readonly arcs: 'quarters' | 'equal' | 'quartersOfRay' | 'equalOfRay' | 'axes';
}

export const WINNERS: Rules = {
  presets: 'halfOff',
  held: 'odd',
  sides: 'both',
  inner: 'straight',
  outer: 'eachToEight',
  returned: 'endless',
  arcs: 'quarters',
};

export const RIVALS: { readonly [Q in Question]: readonly Rules[Q][] } = {
  presets: ['on', 'allOff'],
  held: ['wound', 'nothing'],
  sides: ['out'],
  inner: ['byCorner', 'crossing'],
  outer: ['acrossAtEight', 'bevelled', 'uncut', 'round'],
  returned: ['ended', 'closed'],
  arcs: ['equal', 'quartersOfRay', 'equalOfRay', 'axes'],
};

/* -------------------------------------------------------------------------- */
/* round one line                                                             */
/* -------------------------------------------------------------------------- */

type Corners = readonly Point[];
type Vector = Point;

/** Points nearer than this are one. */
const SAME = 1e-6;
/** The sine of a turn that is only what arithmetic leaves of one right back. */
const NO_TURN = 1e-9;
/** The most a point is from the corner it goes round, in halves of the pen. */
const MOST = 8;

const isSame = (a: Point, b: Point): boolean => Math.hypot(b[0] - a[0], b[1] - a[1]) < SAME;
const wayFrom = ([ax, ay]: Point, [bx, by]: Point): Vector => {
  const length = Math.hypot(bx - ax, by - ay);
  return [(bx - ax) / length, (by - ay) / length];
};
/** To the left of a way, on a page whose second axis runs down. */
const leftOf = ([x, y]: Vector): Vector => [y, -x];
const onwards = ([x, y]: Point, [dx, dy]: Vector, by: number): Point => [x + dx * by, y + dy * by];

/** What the left side of a line `out` wide goes through at a corner between two ways. */
function besideCorner(
  at: Point,
  [came, goes]: readonly [Vector, Vector],
  out: number,
  { inner, outer }: Rules,
): Corners {
  const [before, after] = [leftOf(came), leftOf(goes)];
  const [from, to] = [onwards(at, before, out), onwards(at, after, out)];
  const cos = came[0] * goes[0] + came[1] * goes[1];
  const turned = came[0] * goes[1] - came[1] * goes[0];
  const isBack = cos < 0 && Math.abs(turned) < NO_TURN;
  const crossing = (): Point =>
    onwards(onwards(at, before, out / (1 + cos)), after, out / (1 + cos));
  if (isBack) return inner === 'byCorner' ? [from, at, to] : [from, to];
  if (turned < 0) {
    if (inner === 'crossing') return [crossing()];
    return inner === 'byCorner' ? [from, at, to] : [from, to];
  }
  if (outer === 'round') {
    const [start, by] = [Math.atan2(before[1], before[0]), Math.atan2(turned, cos)];
    return Array.from({ length: 9 }, (_, i) => {
      const angle = start + (by * i) / 8;
      return onwards(at, [Math.cos(angle), Math.sin(angle)], out);
    });
  }
  /** The cosine of half the turn: the two sides meet so much further off than the pen is wide. */
  const half = Math.sqrt((1 + cos) / 2);
  if (outer === 'uncut' || 1 / half <= MOST) return [crossing()];
  if (outer === 'bevelled') return [from, to];
  const on =
    outer === 'eachToEight' ? Math.sqrt(MOST ** 2 - 1) : (MOST - half) / Math.sqrt(1 - half ** 2);
  return [onwards(from, came, on * out), onwards(to, goes, -on * out)];
}

/** The left side of a line `out` wide, which goes on from its last corner to its first or ends there. */
export function sideOf(line: Corners, goesOn: boolean, out: number, rules: Rules): Corners {
  return line.flatMap((at, i) => {
    const before = i === 0 && !goesOn ? undefined : line.at(i - 1);
    const after = line[i + 1] ?? (goesOn ? line[0] : undefined);
    const came = before === undefined ? undefined : wayFrom(before, at);
    const goes = after === undefined ? undefined : wayFrom(at, after);
    if (came && goes) return besideCorner(at, [came, goes], out, rules);
    const only = came ?? goes;
    return only === undefined ? [] : [onwards(at, leftOf(only), out)];
  });
}

/** A run without the points it has twice in a row, its last one among them where it ends at its first. */
export function lineOf({ points }: Run): { readonly line: Corners; readonly returns: boolean } {
  const once = points.filter((point, i) => i === 0 || !isSame(point, points[i - 1] ?? point));
  const [first, last] = [once[0], once.at(-1)];
  const returns =
    once.length > 1 && first !== undefined && last !== undefined && isSame(first, last);
  return { line: returns ? once.slice(0, -1) : once, returns };
}

/* -------------------------------------------------------------------------- */
/* round all of a path                                                        */
/* -------------------------------------------------------------------------- */

const united = (rings: readonly Corners[], isHeld: (winding: number) => boolean): Corners[] =>
  ringsRound(
    rings.map((ring) => ring.map(([x, y]) => ({ x: x * EMU_PER_POINT, y: y * EMU_PER_POINT }))),
    isHeld,
  ).map((ring) => ring.map(({ x, y }): Point => [x / EMU_PER_POINT, y / EMU_PER_POINT]));

/** The rings round what a path's runs hold and their lines widened by `out`, in PowerPoint's order. */
export function ringsAround(
  runs: readonly Run[],
  out: number,
  rules: Rules = WINNERS,
): readonly Corners[] {
  const lines = runs.map((run) => {
    const { line, returns } = lineOf(run);
    const closed = run.closed || (returns && rules.returned === 'closed');
    return { line, closed, goesOn: closed || (returns && rules.returned === 'endless') };
  });
  const held = united(
    lines.filter(({ closed }) => closed).map(({ line }) => line),
    (winding) => ({ odd: winding % 2 !== 0, wound: winding !== 0, nothing: false })[rules.held],
  );
  const widened = lines.flatMap(({ line, closed, goesOn }): Corners[] => {
    if (closed && rules.sides === 'out') return [];
    const [left, right] = [line, line.toReversed()].map((way) => sideOf(way, goesOn, out, rules));
    if (left === undefined || right === undefined) return [];
    return goesOn ? [left, right] : [[...left, ...right]];
  });
  const outside = rules.sides === 'out' ? held.map((ring) => sideOf(ring, true, out, rules)) : [];
  return united([...held, ...widened, ...outside], (winding) => winding > 0);
}

/* -------------------------------------------------------------------------- */
/* a probe's paths                                                            */
/* -------------------------------------------------------------------------- */

/** Pixels of the export to a point. */
const EXPORTED = 2;
const halved = halvedUntil(bendsLittle, (v) => v);
/** The ends of the chords the export draws a curve as, past its start. */
function chordsOf([from, near, far, to]: Curve): Corners {
  const inPixels = ([x, y]: Point): Point => [x * EXPORTED, y * EXPORTED];
  const ends = halved([inPixels(from), inPixels(near), inPixels(far), inPixels(to)]);
  return ends.map(([x, y]) => [x / EXPORTED, y / EXPORTED]);
}

interface Arc {
  readonly middle: Point;
  /** Across and down. */
  readonly radii: Point;
  /** Radians on the circle its ellipse is a stretched one of. */
  readonly from: number;
  readonly by: number;
}

/** An angle with one part of it stretched, as many whole turns on as it was. */
function stretched(angle: number, [across, down]: Point): number {
  const own = Math.atan2(Math.sin(angle) * across, Math.cos(angle) * down);
  return own + 2 * Math.PI * Math.round((angle - own) / (2 * Math.PI));
}

const CUTS: Readonly<Record<Rules['arcs'], Cut>> = {
  quarters: inQuarters,
  equal: equally,
  quartersOfRay: inQuarters,
  equalOfRay: equally,
  axes: atAxes,
};

function chordsAlong({ middle, radii, from, by }: Arc, { arcs }: Rules): Corners {
  const cut = CUTS[arcs];
  const [rx, ry] = radii;
  const ofRay = arcs === 'quartersOfRay' || arcs === 'equalOfRay';
  const ray = stretched(from, [ry, rx]);
  const angles = ofRay
    ? cut(ray, stretched(from + by, [ry, rx]) - ray).map((angle) => stretched(angle, radii))
    : cut(from, by);
  return angles
    .slice(1)
    .flatMap((to, i) => chordsOf(arcAbout(middle, radii, [angles[i] ?? to, to])));
}

/** An SVG arc by its middle and its angles (SVG 2, appendix B.2.4). */
function arcOf({ from, to, rx, ry, largeArc, sweep }: Extract<PathSegment, { kind: 'arc' }>): Arc {
  const [hx, hy] = [(from.x - to.x) / 2 / rx, (from.y - to.y) / 2 / ry];
  const long = hx * hx + hy * hy;
  const off = Math.sqrt(Math.max(0, 1 / long - 1)) * (largeArc === sweep ? -1 : 1);
  const middle = { x: off * hy, y: -off * hx };
  const [start, end] = [
    Math.atan2(hy - middle.y, hx - middle.x),
    Math.atan2(-hy - middle.y, -hx - middle.x),
  ];
  const turn = 2 * Math.PI;
  const forward = (((end - start) % turn) + turn) % turn;
  return {
    middle: [(from.x + to.x) / 2 + middle.x * rx, (from.y + to.y) / 2 + middle.y * ry],
    radii: [rx, ry],
    from: start,
    by: sweep ? forward : forward - turn,
  };
}

/** How long the side of next to nothing is that arithmetic leaves of a run which an arc brings back. */
const LEFT = 1e-5;

/** A path's segments, in EMU, as runs by their corners and the ends of their curves' chords. */
function runsOf(segments: readonly PathSegment[], leaves: Probe['leaves'], rules: Rules): Run[] {
  const runs: { points: Point[]; closed: boolean }[] = [];
  const pointOf = ({ x, y }: { readonly x: number; readonly y: number }): Point => [
    x / EMU_PER_POINT,
    y / EMU_PER_POINT,
  ];
  for (const segment of segments) {
    const run = runs.at(-1);
    if (segment.kind === 'move') {
      runs.push({ points: [pointOf(segment.to)], closed: false });
      continue;
    }
    const from = run?.points.at(-1);
    if (run === undefined || run.closed || from === undefined)
      throw new Error('a run of a preset begins without a move');
    if (segment.kind === 'close') {
      const [start = from] = run.points;
      if (leaves !== undefined) run.points.splice(-1, 1, onwards(start, leaves, -LEFT));
      run.closed = true;
    } else if (segment.kind === 'line') run.points.push(pointOf(segment.to));
    else if (segment.kind === 'arc') {
      const { middle, radii, ...angles } = arcOf(segment);
      const [centre, across] = [
        pointOf({ x: middle[0], y: middle[1] }),
        pointOf({ x: radii[0], y: radii[1] }),
      ];
      run.points.push(...chordsAlong({ middle: centre, radii: across, ...angles }, rules));
    } else if (segment.kind === 'cubic') {
      run.points.push(
        ...chordsOf([from, pointOf(segment.c1), pointOf(segment.c2), pointOf(segment.to)]),
      );
    } else {
      const [bend, to] = [pointOf(segment.c1), pointOf(segment.to)];
      const third = (end: Point): Point => [(end[0] + 2 * bend[0]) / 3, (end[1] + 2 * bend[1]) / 3];
      run.points.push(...chordsOf([from, third(from), third(to), to]));
    }
  }
  return runs;
}

interface Path {
  readonly runs: readonly Run[];
  /** It says `extrusionOk="0"`, and is lined as any other shape's. */
  readonly flat: boolean;
}

function pathsOf({ track, size, leaves }: Probe, rules: Rules): readonly Path[] {
  if (track.kind === 'runs') return [{ runs: track.runs, flat: false }];
  if (track.kind === 'arc') {
    const radii: Point = [size[0] / 2, size[1] / 2];
    const [from, to] = [track.from, track.from + track.by].map((degrees) =>
      stretched((degrees * Math.PI) / 180, radii),
    ) as [number, number];
    const start: Point = [radii[0] * (1 + Math.cos(from)), radii[1] * (1 + Math.sin(from))];
    const chords = chordsAlong({ middle: radii, radii, from, by: to - from }, rules);
    return [{ runs: [{ points: [start, ...chords], closed: false }], flat: false }];
  }
  const preset = getPreset(track.name);
  if (preset === undefined) throw new Error(`no preset ${track.name}`);
  const [w, h] = [size[0] * EMU_PER_POINT, size[1] * EMU_PER_POINT];
  return resolveGeometry(preset, { w, h })
    .paths.filter(({ stroke }) => stroke)
    .map(({ segments, extrusionOk }) => ({
      runs: runsOf(segments, extrusionOk ? leaves : undefined, rules),
      flat: !extrusionOk,
    }));
}

/** What a pen is drawn along. */
export interface Line {
  readonly points: Corners;
  readonly closed: boolean;
  /** Whether it is a border, and not the line of a path that says it is flat. */
  readonly border: boolean;
}

/** The lines a probe's pen is drawn along, in order. */
export const linesOf = (probe: Probe, rules: Rules): readonly Line[] =>
  pathsOf(probe, rules).flatMap(({ runs, flat }): readonly Line[] => {
    if (flat || rules.presets === 'on') return runs.map((run) => ({ ...run, border: !flat }));
    const out = rules.presets === 'allOff' ? probe.w : probe.w / 2;
    return ringsAround(runs, out, rules).map((points) => ({ points, closed: true, border: true }));
  });
