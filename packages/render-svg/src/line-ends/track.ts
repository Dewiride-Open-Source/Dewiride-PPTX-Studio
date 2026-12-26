/** One run of a path, as a line that can be walked along, cut short and turned round. */

import { pathData, type PathSegment, type Point } from '@pptx-studio/geometry';

import { arcAbout, chordsOf, type Cubic, type InPixels } from './round.js';

/** What a run is drawn with: every segment but the ones that begin and close it. */
export type Step = Exclude<PathSegment, { readonly kind: 'move' | 'close' }>;

export interface Track {
  readonly start: Point;
  /** At least one. */
  readonly steps: readonly Step[];
  readonly closed: boolean;
}

/** The runs of a path that draw anything. */
export function tracksOf(segments: readonly PathSegment[]): readonly Track[] {
  const tracks: Track[] = [];
  let start: Point = { x: 0, y: 0 };
  let steps: Step[] = [];
  const finish = (closed: boolean): void => {
    if (steps.length > 0) tracks.push({ start, steps, closed });
    steps = [];
  };
  for (const segment of segments) {
    if (segment.kind === 'move') {
      finish(false);
      start = segment.to;
    } else if (segment.kind === 'close') {
      // What follows without a move goes on from where this run began, as it does in SVG.
      finish(true);
    } else {
      steps.push(segment);
    }
  }
  finish(false);
  return tracks;
}

/** A line by its corners, of which it has one at least. */
export type Corners = readonly [start: Point, ...rest: Point[]];

/** A run as SVG path data. */
export const trackData = ({ start, steps, closed }: Track): string =>
  pathData([
    { kind: 'move', to: start },
    ...steps,
    ...(closed ? [{ kind: 'close' } as const] : []),
  ]);

/** An open line by its corners, as SVG path data. */
export const dataOf = (corners: readonly Point[]): string =>
  pathData(corners.map((to, i) => ({ kind: i === 0 ? 'move' : 'line', to })));

/** An outline by its corners, as SVG path data. */
export const closedData = (corners: readonly Point[]): string => `${dataOf(corners)}Z`;

export const endOf = ({ start, steps }: Track): Point => steps.at(-1)?.to ?? start;

export const apart = (a: Point, b: Point): number => Math.hypot(b.x - a.x, b.y - a.y);

/** The way from one point to another, a unit long, or `null` where they are one. */
export function wayTo(from: Point, to: Point): Point | null {
  const length = apart(from, to);
  return length === 0 ? null : { x: (to.x - from.x) / length, y: (to.y - from.y) / length };
}

const between = (a: Point, b: Point, t: number): Point => ({
  x: a.x + (b.x - a.x) * t,
  y: a.y + (b.y - a.y) * t,
});

/** One EMU, the finest a file is written in: points no further apart are one. */
export const SAME = 1;

/** An open run drawn the other way. */
export function reversed({ start, steps }: Track): Track {
  let from = start;
  const back = steps.map((step): Step => {
    const to = from;
    from = step.to;
    switch (step.kind) {
      case 'line':
      case 'quad':
        return { ...step, to };
      case 'cubic':
        return { kind: 'cubic', c1: step.c2, c2: step.c1, to };
      case 'arc':
        return { ...step, from: step.to, to, sweep: !step.sweep };
    }
  });
  return { start: from, steps: back.toReversed(), closed: false };
}

/* -------------------------------------------------------------------------- */
/* along one step                                                             */
/* -------------------------------------------------------------------------- */

/**
 * How many parts a curve, or each quarter an arc turns, is looked through in for where it leaves a
 * circle.
 */
const PARTS = 64;

/** A step by its place at each `t` from 0 to 1, and what is left of it after one. */
interface Course {
  readonly parts: number;
  /** The step as cubics; none of a straight one. */
  readonly cubics: () => readonly Cubic[];
  readonly place: (t: number) => Point;
  readonly after: (t: number) => Step;
}

/** An arc by its angles about its centre, read on the circle its ellipse is a stretched one of. */
function arcCourse(from: Point, arc: Extract<Step, { readonly kind: 'arc' }>): Course {
  const { rx, ry, sweep, largeArc, to } = arc;
  const [a, b] = [from, to].map(({ x, y }): Point => ({ x: x / rx, y: y / ry })) as [Point, Point];
  const chord = apart(a, b);
  // The centre lies off the chord's middle, to the side the two flags say.
  const off =
    (Math.sqrt(Math.max(0, 1 - (chord * chord) / 4)) / chord) * (sweep === largeArc ? -1 : 1);
  const middle = between(a, b, 0.5);
  const centre = { x: middle.x - (b.y - a.y) * off, y: middle.y + (b.x - a.x) * off };
  const angle = ({ x, y }: Point): number => Math.atan2(y - centre.y, x - centre.x);
  const turn = 2 * Math.PI;
  const forward = (((angle(b) - angle(a)) % turn) + turn) % turn;
  const swept = sweep ? forward : forward - turn;
  const stretched = ({ x, y }: Point): Point => ({ x: x * rx, y: y * ry });
  const place = (t: number): Point => {
    const at = angle(a) + swept * t;
    return stretched({ x: centre.x + Math.cos(at), y: centre.y + Math.sin(at) });
  };
  return {
    parts: PARTS * Math.ceil(Math.abs(swept) / (turn / 4)),
    cubics: () =>
      arcAbout(centre, a, swept).map(({ c1, c2, to: end }): Cubic => ({
        kind: 'cubic',
        c1: stretched(c1),
        c2: stretched(c2),
        to: stretched(end),
      })),
    place,
    after: (t) => ({ ...arc, from: place(t), largeArc: Math.abs(swept) * (1 - t) > Math.PI }),
  };
}

function courseOf(from: Point, step: Step): Course {
  const { to } = step;
  const straight: Course = {
    parts: 1,
    cubics: () => [],
    place: (t) => between(from, to, t),
    after: () => step,
  };
  switch (step.kind) {
    case 'line':
      return straight;
    case 'quad': {
      const last = (t: number): Point => between(step.c1, to, t);
      const third = (end: Point): Point => between(end, step.c1, 2 / 3);
      return {
        parts: PARTS,
        cubics: () => [{ kind: 'cubic', c1: third(from), c2: third(to), to }],
        place: (t) => between(between(from, step.c1, t), last(t), t),
        after: (t) => ({ kind: 'quad', c1: last(t), to }),
      };
    }
    case 'cubic': {
      const { c1, c2 } = step;
      const [one, two, three] = [
        (t: number): Point => between(from, c1, t),
        (t: number): Point => between(c1, c2, t),
        (t: number): Point => between(c2, to, t),
      ];
      const later = (t: number): Point => between(two(t), three(t), t);
      return {
        parts: PARTS,
        cubics: () => [step],
        place: (t) => between(between(one(t), two(t), t), later(t), t),
        after: (t) => ({ kind: 'cubic', c1: later(t), c2: three(t), to }),
      };
    }
    case 'arc':
      // An arc of no width or height is a straight line, in SVG as here.
      return step.rx === 0 || step.ry === 0 || apart(from, to) === 0
        ? straight
        : arcCourse(from, step);
  }
}

/** A step as the cubic curves it is drawn in; none of a straight one. */
export const curvesOf = (from: Point, step: Step): readonly Cubic[] =>
  courseOf(from, step).cubics();

/* -------------------------------------------------------------------------- */
/* along a run                                                                */
/* -------------------------------------------------------------------------- */

/**
 * A run by its corners and the ends of the chords PowerPoint draws its curves as, no two the same
 * in a row; `onto` puts its points where they are cut.
 */
export function chordsAlong(
  { start, steps }: Track,
  inPixels: InPixels,
  onto: (point: Point) => Point = (point) => point,
): Corners {
  const corners: [Point, ...Point[]] = [onto(start)];
  let from = start;
  for (const step of steps) {
    let at = onto(from);
    const ends = curvesOf(from, step).flatMap(({ c1, c2, to }) => {
      const chords = chordsOf(at, { c1: onto(c1), c2: onto(c2), to: onto(to) }, inPixels);
      at = onto(to);
      return chords;
    });
    for (const corner of [...ends.slice(0, -1), onto(step.to)]) {
      if (apart(corners.at(-1) ?? corner, corner) > SAME) corners.push(corner);
    }
    from = step.to;
  }
  return corners;
}

/** The corners of a closed line, each of them once. */
export function ringOf(corners: readonly Point[]): readonly Point[] {
  const [start] = corners;
  const returns = start !== undefined && apart(start, corners.at(-1) ?? start) <= SAME;
  return returns ? corners.slice(0, -1) : corners;
}

/** A run straight from each corner to the next. */
export const trackAlong = ([start, ...rest]: Corners, closed: boolean): Track => ({
  start,
  steps: rest.map((to) => ({ kind: 'line', to })),
  closed,
});

/** How long a line is by its corners. */
export const lengthOf = (corners: readonly Point[]): number =>
  corners.reduce((sum, corner, i) => sum + apart(corners[i - 1] ?? corner, corner), 0);

/** A stretch of a line, as lengths along it from its start. */
export interface Stretch {
  readonly from: number;
  readonly to: number;
  /** How far it goes on past its own two ends, straight. */
  readonly before: number;
  readonly after: number;
}

/** Stretches of a line by their corners, each of which begins no sooner than the one before it. */
export function stretchesOf(
  corners: readonly Point[],
  stretches: readonly Stretch[],
): readonly (readonly Point[])[] {
  let begun = 0;
  const legs = corners.slice(1).map((end, i) => {
    const start = corners[i] ?? end;
    const [from, to] = [begun, begun + apart(start, end)];
    begun = to;
    return { to, end, place: (at: number) => between(start, end, (at - from) / (to - from)) };
  });
  const last = legs.length - 1;
  let first = 0;
  return stretches.map(({ from, to, before, after }) => {
    // One that begins or ends on a corner has nothing of the leg past it.
    while (first < last && from >= (legs[first]?.to ?? NaN) - SAME) first++;
    const out: Point[] = [];
    for (let i = first; i <= last; i++) {
      const leg = legs[i];
      if (leg === undefined) break;
      if (i === first) out.push(leg.place(from - before));
      if (i === last || to <= leg.to + SAME) return [...out, leg.place(to + after)];
      out.push(leg.end);
    }
    return out;
  });
}

/** The way a run sets out, or `null` for one that goes nowhere. */
export function headingOf({ start, steps }: Track): Point | null {
  for (const step of steps) {
    const to = step.kind === 'line' ? step.to : courseOf(start, step).place(1 / 1024);
    const way = wayTo(start, to);
    if (way !== null) return way;
  }
  return null;
}

/** Where a run is first further than `reach` from its start, and the steps it goes on with. */
export function leave(
  { start, steps }: Track,
  reach: number,
): { readonly at: Point; readonly rest: readonly Step[] } | null {
  let from = start;
  for (const [i, step] of steps.entries()) {
    const { parts, place, after } = courseOf(from, step);
    const outside = (t: number): boolean => apart(start, place(t)) > reach;
    const first = Array.from({ length: parts }, (_, k) => (k + 1) / parts).find(outside);
    if (first !== undefined) {
      let [near, far] = [first - 1 / parts, first];
      // Halved until the two are one number.
      for (
        let middle = (near + far) / 2;
        middle > near && middle < far;
        middle = (near + far) / 2
      ) {
        if (outside(middle)) far = middle;
        else near = middle;
      }
      return { at: place(far), rest: [after(far), ...steps.slice(i + 1)] };
    }
    from = step.to;
  }
  return null;
}
