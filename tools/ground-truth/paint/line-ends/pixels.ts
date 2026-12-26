/**
 * Where a line and what is round or slanted of it lie among the pixels of an export of one to the
 * point.
 */

import {
  bandOutline,
  bendsLittle,
  BLACK,
  blankPicture,
  EXPORT_CHORDS,
  halfTurn,
  halvedUntil,
  kept,
  legsOf,
  paint,
  quarterTurn,
  steppedBy,
  type Chords,
  type Flat,
  type Keep,
  type Picture,
  type Polygon,
  type Sampling,
} from '../../lib/raster.ts';
import { cornersOf, curvesOf, elbow, pathFigures, type Figure, type Rules } from './models.ts';
import { extentOf, type Point, type Probe, type Run } from './probes.ts';

/** Room round a line for its head, in pixels. */
const MARGIN = 40;

const half = (a: Point, b: Point): Point => [(a[0] + b[0]) / 2, (a[1] + b[1]) / 2];

/** Halved until it is less than a sixteenth of a pixel long, a curve is as good as whole. */
const SHORT: Flat = ([from, , , to]) => Math.hypot(to[0] - from[0], to[1] - from[1]) < 1 / 16;

/** How a curve is cut, as `curve` and `steps` have it. */
const STEPS: { readonly [R in Rules['steps']]: Chords } = {
  tenBits: EXPORT_CHORDS,
  thirteenBits: steppedBy(2 ** 13),
  exact: halvedUntil(bendsLittle),
};
const CHORDS: { readonly [R in Exclude<Rules['curve'], 'bend'>]: Chords } = {
  chord: halvedUntil(([from, near, far, to]) => {
    const [dx, dy] = [to[0] - from[0], to[1] - from[1]];
    const off = ([x, y]: Point): number => Math.abs((x - from[0]) * dy - (y - from[1]) * dx);
    return Math.max(off(near), off(far)) <= Math.hypot(dx, dy) / 4;
  }),
  whole: halvedUntil(SHORT),
};
const chordsBy = ({ curve, steps }: Rules): Chords =>
  curve === 'bend' ? STEPS[steps] : CHORDS[curve];

/** Draws what is round of a figure by its corners. */
type Outline = (points: readonly Point[], keep: Keep, chords: Chords) => readonly Polygon[];

/** The outline round caps make of a figure given by the corners and the tip of each of its ends. */
const capsule: Outline = ([a, b, , c, d], keep, chords) => {
  if (!a || !b || !c || !d) return [];
  const [from, to] = [half(a, b), half(c, d)];
  const radius = Math.hypot(a[0] - b[0], a[1] - b[1]) / 2;
  const heading = Math.atan2(from[1] - to[1], from[0] - to[0]);
  return [
    [
      ...halfTurn(from, heading, radius, keep, chords),
      ...halfTurn(to, heading + Math.PI, radius, keep, chords),
    ],
  ];
};

/** The outline of an ellipse given by the ends of its two axes, in turn. */
const ellipse: Outline = ([a, b, c, d], keep, chords) => {
  if (!a || !b || !c || !d) return [];
  const quarters: readonly (readonly [Point, Point])[] = [
    [a, b],
    [b, c],
    [c, d],
    [d, a],
  ];
  return [quarters.flatMap(([from, to]) => quarterTurn(half(a, c), from, to, keep, chords))];
};

/** An open arrow given by its point and by the outer and the inner corner of each arm's end. */
const openArrow: Outline = ([tip, out, otherOut, inner, otherIn], keep, chords) => {
  if (!tip || !out || !otherOut || !inner || !otherIn) return [];
  const middle = half(half(out, inner), half(otherOut, otherIn));
  const [ax, ay] = [tip[0] - middle[0], tip[1] - middle[1]];
  const arm = (outer: Point, within: Point): readonly Polygon[] => {
    const end = half(outer, within);
    const [nx, ny] = [outer[0] - end[0], outer[1] - end[1]];
    // The arms meet on the axis, where the middle of this one comes to it.
    const along = ((end[0] - middle[0]) * nx + (end[1] - middle[1]) * ny) / (ax * nx + ay * ny);
    const meet: Point = [middle[0] + ax * along, middle[1] + ay * along];
    const [bx, by] = [end[0] - meet[0], end[1] - meet[1]];
    const round = halfTurn(end, Math.atan2(by, bx), Math.hypot(nx, ny), keep, chords);
    const fromOuter = by * nx - bx * ny > 0;
    return [
      // Its outside is one edge to the arrow's point; its inside ends beside where the arms meet.
      [outer, tip, meet, end],
      [
        ...(fromOuter ? round.toReversed() : round),
        outer,
        meet,
        [meet[0] - nx, meet[1] - ny],
        within,
      ],
    ];
  };
  return [...arm(out, inner), ...arm(otherOut, otherIn)];
};

/** What a square on its corner sweeps along a line, half a pixel out each way. */
const swept: Outline = (points) =>
  points.slice(1).flatMap((to, i): readonly Polygon[] => {
    const from = points[i] ?? to;
    const [dx, dy] = [to[0] - from[0], to[1] - from[1]];
    if (dx === 0 && dy === 0) return [];
    const flat = Math.abs(dx) >= Math.abs(dy);
    const beside = ([x, y]: Point, along: number, across: number): Point =>
      flat
        ? [x + (Math.sign(dx) * along) / 2, y + across / 2]
        : [x + across / 2, y + (Math.sign(dy) * along) / 2];
    return [
      [
        ...[beside(from, 0, -1), beside(to, 0, -1), beside(to, 1, 0)],
        ...[beside(to, 0, 1), beside(from, 0, 1), beside(from, -1, 0)],
      ],
    ];
  });

const OUTLINES: { readonly [K in Exclude<Figure['kind'], 'bent' | 'band'>]: Outline } = {
  polygon: (points) => [points],
  capped: capsule,
  ellipse,
  open: openArrow,
  swept,
};

/** A line of curves by the ends of their chords, whose control points are kept before they are cut. */
const cut = (points: readonly Point[], keep: Keep, chords: Chords): readonly Point[] => {
  const [start, ...others] = points.map(([x, y]): Point => [keep(x), keep(y)]);
  const ends = start === undefined ? [] : [start];
  for (let i = 0; i + 2 < others.length; i += 3) {
    const [from, near, far, to] = [ends.at(-1), others[i], others[i + 1], others[i + 2]];
    if (from && near && far && to) ends.push(...chords([from, near, far, to]));
  }
  return ends;
};

const same: Keep = (v) => v;

/** The line an inset pen goes along a curve by. */
function chorded(points: readonly Point[], rules: Rules, keep: Keep): readonly Point[] {
  if (rules.chords === 'ofKept') return cut(points, keep, chordsBy(rules));
  return cut(points, same, halvedUntil(rules.chords === 'uncut' ? SHORT : bendsLittle, same));
}

export function inked(figure: Figure, rules: Rules, keep: Keep): readonly Polygon[] {
  const { kind, band } = figure;
  const chords = chordsBy(rules);
  const points = figure.curved === true ? cut(figure.points, keep, chords) : figure.points;
  const keptAt = (polygon: Polygon): Polygon => polygon.map(([x, y]) => [keep(x), keep(y)]);
  if (kind === 'band' && band !== undefined) {
    return [keptAt(bandOutline(points, band, keep, chords))];
  }
  if (kind === 'bent' || kind === 'band') throw new Error(`a ${kind} line has no picture`);
  return OUTLINES[kind](points, keep, chords).map(keptAt);
}

/** Whether a shape is turned by other than quarters. */
const isAslant = ({ turn = 0 }: Probe): boolean => turn % 90 !== 0;

/**
 * The pen a line is drawn with, never under a pixel (F2), and whole ones where its corners are on
 * them.
 */
const penOf = (probe: Probe, { turned }: Rules): number =>
  Math.max(1, turned === 'asWritten' && isAslant(probe) ? probe.w : Math.floor(probe.w + 0.5));

/** Whether a line is drawn as what a square on its corner sweeps. */
function isSwept(probe: Probe, rules: Rules): boolean {
  const { thin } = rules;
  if (thin === 'band' || probe.algn === 'in' || penOf(probe, rules) !== 1) return false;
  if (thin === 'straightOnly' && curvesOf(probe.track).length > 0) return false;
  if (thin === 'capped' && probe.cap === 'rnd') return false;
  if (probe.dash !== undefined && thin !== 'dashedToo') return false;
  if ((probe.head ?? probe.tail) !== undefined && thin !== 'headedToo') return false;
  return (probe.turn ?? 0) % 180 === 0 || thin === 'turnedToo';
}

/** The line a stroke's figure is about, by the corners of its ends. */
function middleOf({ points, kind }: Figure): readonly Point[] {
  if (kind === 'band') return points;
  const [a, b, c, d] = kind === 'capped' ? points.toSpliced(2, 1) : points;
  if (!a || !b || !c || !d) throw new Error(`a ${kind} figure of ${String(points.length)} points`);
  return [half(a, b), half(c, d)];
}

/** The runs of a probe whose picture is read, a curved one by its curves' own points. */
function runsOf({ track }: Probe): readonly Run[] {
  if (track.kind === 'line') return [{ points: [[0, 0], track.to] }];
  if (track.kind === 'elbow') return [{ points: elbow(track.to) }];
  if (track.kind === 'points') return track.runs;
  if (track.kind === 'box') return [{ points: cornersOf(track), closed: true }];
  const closed = track.kind === 'oval' || track.kind === 'rounded';
  return [{ points: curvesOf(track), closed }];
}

/** How far an outline turns at each of its corners, in radians: over nought to the right. */
function turnsOf(points: readonly Point[]): readonly number[] {
  const legs = legsOf(points, true).filter(
    ({ from, to }) => Math.hypot(to[0] - from[0], to[1] - from[1]) > 1e-9,
  );
  return legs.map(({ angle }, i) => {
    const by = (legs[(i + 1) % legs.length]?.angle ?? NaN) - angle;
    return Math.atan2(Math.sin(by), Math.cos(by));
  });
}

/** Whether an outline never turns one way at a corner and the other at another. */
const turnsOneWay = (turns: readonly number[]): boolean =>
  turns.every((by) => by > -1e-6) || turns.every((by) => by < 1e-6);

const goesOnceRound = (turns: readonly number[]): boolean =>
  Math.abs(Math.abs(turns.reduce((sum, by) => sum + by, 0)) - 2 * Math.PI) < 1e-6;

/**
 * The closed runs of a probe with an inset pen as large as `rules.grown` draws them, in a shape
 * from corner to corner of `box`.
 */
function grown(
  runs: readonly Run[],
  box: readonly Point[],
  { w, track }: Probe,
  { grown: rule }: Rules,
): readonly Run[] {
  const alone = runs.length === 1 || (track.kind === 'points' && track.apart === true);
  return runs.map((run) => {
    const { points, closed } = run;
    const turns = turnsOf(points);
    const hollow = !turnsOneWay(turns) || (rule === 'onceRound' && !goesOnceRound(turns));
    const grows = rule === 'everyClosed' || (rule !== 'never' && alone && !hollow);
    if (closed !== true || !grows) return run;
    const by = rule === 'byPixel' ? 1 : Math.min(1, w);
    const along = (axis: 0 | 1): ((v: number) => number) => {
      const all = (rule === 'inShape' ? box : points).map((point) => point[axis]);
      const [low, high] = [Math.min(...all), Math.max(...all)];
      const middle = (low + high) / 2;
      const size = high - low;
      if (size === 0) return (v) => v;
      if (rule === 'pushed') return (v) => v + Math.sign(v - middle) * by;
      return (v) => middle + ((v - middle) * (size + 2 * by)) / size;
    };
    const [across, down] = [along(0), along(1)];
    return { ...run, points: points.map(([x, y]): Point => [across(x), down(y)]) };
  });
}

/** Where the points of a shape are put, by two opposite corners of its box on the slide. */
type Placing = (from: Point, to: Point) => (point: Point) => Point;

/**
 * What each path of a probe with its corner at `at` is painted as, all of it from corners put where
 * `place` says.
 */
function figuresOf(
  probe: Probe,
  at: Point,
  rules: Rules,
  { place, keep }: { readonly place: Placing; readonly keep: Keep },
): readonly (readonly Figure[])[] {
  const [cx, cy] = extentOf(probe.track);
  const mirrored = (axis: 'h' | 'v', v: number, size: number): number =>
    probe.flips?.includes(axis) === true ? size - v : v;
  const angle = ((probe.turn ?? 0) * Math.PI) / 180;
  const [cos, sin] = [Math.cos(angle), Math.sin(angle)];
  const turned = ([x, y]: Point): Point => {
    const [dx, dy] = [x - at[0] - cx / 2, y - at[1] - cy / 2];
    return [at[0] + cx / 2 + dx * cos - dy * sin, at[1] + cy / 2 + dx * sin + dy * cos];
  };
  const each = (runs: readonly Run[], to: (point: Point) => Point): readonly Run[] =>
    runs.map((run) => ({ ...run, points: run.points.map(to) }));
  const own = each(runsOf(probe), ([x, y]) => [
    at[0] + mirrored('h', x, cx),
    at[1] + mirrored('v', y, cy),
  ]);
  const corners: readonly [Point, Point] = [at, [at[0] + cx, at[1] + cy]];
  const larger = (runs: readonly Run[], box: readonly Point[]): readonly Run[] =>
    probe.algn === 'in' ? grown(runs, box, probe, rules) : runs;
  const put = place(turned(corners[0]), turned(corners[1]));
  const onTheSlide = (point: Point): Point => put(turned(point));
  // Quarter turns only change a shape's own axes for the slide's, whose pixels it is put on.
  const runs =
    isAslant(probe) && rules.grown !== 'onSlide'
      ? each(larger(own, corners), onTheSlide)
      : larger(each(own, onTheSlide), corners.map(onTheSlide));
  const apart = probe.track.kind === 'points' && probe.track.apart === true;
  const bent = curvesOf(probe.track).length > 0;
  const curved = bent && probe.algn !== 'in';
  const drawnRuns =
    bent && !curved
      ? runs.map((run) => ({ ...run, points: chorded(run.points, rules, keep) }))
      : runs;
  const track = { kind: 'points', runs: drawnRuns, apart } as const;
  const drawn = { ...probe, w: penOf(probe, rules), track };
  if (!isSwept(probe, rules)) {
    return pathFigures(drawn, rules).map((figures) =>
      figures.map((figure) => ({ ...figure, curved })),
    );
  }
  const { cap: _, ...uncapped } = drawn;
  const ends = [probe.head, probe.tail].filter((end) => end !== undefined).length;
  return pathFigures(rules.thin === 'capped' ? drawn : uncapped, rules).map((figures) =>
    figures.map((figure, i): Figure =>
      i >= figures.length - ends ? figure : { points: middleOf(figure), kind: 'swept', curved },
    ),
  );
}

/** The figures of a probe's paths laid down as `rules.clear` has it. */
function lay(
  page: Picture,
  paths: readonly (readonly (readonly Polygon[])[])[],
  alpha: number,
  { clear }: Rules,
  sampling: Sampling | undefined,
): void {
  if (clear === 'layered') {
    for (const figure of paths.flat()) paint(page, figure, BLACK, sampling);
    page.grey.forEach((grey, i) => (page.grey[i] = 255 - (255 - grey) * alpha));
    return;
  }
  const together = {
    once: [paths.flat(2)],
    eachPath: paths.map((figures) => figures.flat()),
    eachFigure: paths.flat(),
  }[clear];
  for (const figure of together) paint(page, figure, { ...BLACK, alpha }, sampling);
}

export function pictureOf(probe: Probe, at: Point, rules: Rules, keep: Keep = kept): Picture {
  const [cx, cy] = extentOf(probe.track);
  const page = blankPicture(
    Math.floor(at[0]) - MARGIN,
    Math.floor(at[1]) - MARGIN,
    Math.ceil(at[0] + cx) + MARGIN,
    Math.ceil(at[1] + cy) + MARGIN,
  );
  const pen = penOf(probe, rules);
  const past = rules.grid === 'unmoved' || pen % 2 === 0 ? 0 : 0.5;
  const whole = (v: number): number => Math.floor(v + 0.5 + 1e-6) + past;
  const byCorner: Placing =
    () =>
    ([x, y]) => [whole(x), whole(y)];
  // A path that does not say how large it is has its points in EMU, whatever its shape's size.
  const ownSize = probe.track.kind === 'points' && probe.track.sized !== true;
  const moved = rules.grid === 'moved' || (ownSize && rules.grid !== 'stretched');
  const byBox: Placing = (from, to) => {
    const along = (axis: 0 | 1): ((v: number) => number) => {
      const [start, end] = [from[axis], to[axis]];
      const [first, last] = [whole(start), whole(end)];
      if (moved || start === end) return (v) => v + first - start;
      return (v) => first + ((v - start) * (last - first)) / (end - start);
    };
    const [across, down] = [along(0), along(1)];
    return ([x, y]) => [across(x), down(y)];
  };
  const written: Placing = () => (point) => point;
  const placed = rules.grid === 'corners' || rules.turned === 'together' ? byCorner : byBox;
  const lies = rules.grid === 'lies' || (rules.turned !== 'together' && isAslant(probe));
  const drawnBy = (place: Placing) => figuresOf(probe, at, rules, { place, keep });
  const line = drawnBy(lies ? written : placed);
  const apart = rules.grid === 'headStays' ? drawnBy(written) : line;
  const drawn = line.map((figures, i) =>
    probe.tail === undefined ? figures : [...figures.slice(0, -1), ...(apart[i] ?? []).slice(-1)],
  );
  const sampling = rules.grid === 'crisp' ? { across: 1, down: 1, inset: 0.5 } : undefined;
  const paths = drawn.map((figures) => figures.map((figure) => inked(figure, rules, keep)));
  lay(page, paths, (probe.alpha ?? 100) / 100, rules, sampling);
  return page;
}
