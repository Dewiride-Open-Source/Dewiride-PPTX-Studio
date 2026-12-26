/**
 * The readings C13's probes are scored against: each rule, its rivals, and what either draws.
 *
 * Lengths are points from the shape's corner, and widths are counted in pens until they are drawn.
 */

import {
  atAxes,
  bandOutline,
  bendsLittle,
  equally,
  goesStraightOn,
  halvedUntil,
  inQuarters,
  type Band,
  type Cap,
  type Cut,
  type Join,
} from '../../lib/raster.ts';
import { lineOf, ringsAround, sideOf, WINNERS as BORDER } from '../picture-borders/models.ts';

import {
  extentOf,
  isPictured,
  type End,
  type EndSize,
  type Point,
  type Probe,
  type Question,
  type Track,
} from './probes.ts';

/** One painted figure, by the corners a reading is sure of: all it has where it is a `polygon`. */
export interface Figure {
  readonly points: readonly Point[];
  readonly kind: 'polygon' | 'bent' | 'capped' | 'ellipse' | 'open' | 'band' | 'swept';
  /** Whether its points are cubic curves' own, each curve's end the next one's start. */
  readonly curved?: boolean;
  /** What lies beside its points where it is a `band`. */
  readonly band?: Band;
}

/** One answer to each question. `RIVALS` lists every other answer worth ruling out. */
export interface Rules {
  /**
   * An open arrow has sizes of its own and a stealth a notch by its length; or one table for all;
   * or a quarter's notch.
   */
  readonly head: 'own' | 'oneTable' | 'quarterNotch';
  /**
   * The line stops half a pen inside a triangle, at a notch, at a V's own corner; or never, or at
   * the back, or 2.5 pens short.
   */
  readonly cut: 'inside' | 'tip' | 'back' | 'fixed';
  /**
   * A head is sized from a pen of two points or more and a V drawn with the line's own; or both
   * from one or the other.
   */
  readonly pen: 'twoPoints' | 'own' | 'allTwo';
  /**
   * Which way a head points on a bend: from where the line meets it, along the line's end, from its
   * far edge, or from the cut.
   */
  readonly turn: 'meets' | 'tangent' | 'farEdge' | 'cut';
  /**
   * Two heads on one line: the second is fitted to what the first has left, or neither knows of the
   * other, or the tail is first.
   */
  readonly order: 'headFirst' | 'apart' | 'tailFirst';
  /**
   * At a headed end a square cap is dropped and a round one is not; or both are kept, or both
   * dropped.
   */
  readonly cap: 'roundOnly' | 'kept' | 'dropped';
  /** A V's own corner is a mitre, or the line's join. */
  readonly join: 'mitre' | 'asLine';
  /** Dashes are counted from where the line is cut, or from its written start. */
  readonly dash: 'fromCut' | 'fromTip';
  /** A line that ends before its head does is not drawn, or is drawn as far as the cut. */
  readonly short: 'gone' | 'stub';
  /**
   * Heads are on every run of the first open path with a stroke, tails of the last; or of any open
   * path; or on the outermost runs; or on all.
   */
  readonly parts: 'openPaths' | 'unstrokedToo' | 'outermost' | 'everyRun';
  /**
   * A square cap lengthens a dashed line's own two ends, the last from a dash that has half a pen of line
   * after it or less; or from one that has none; or every dash; or every dash, shortened for it; or nothing.
   */
  readonly square: 'lineEnds' | 'metEnds' | 'everyDash' | 'compensated' | 'dropped';
  /**
   * A round cap is inside its dash, and a dash's own line begins with the line's, but a pen into a
   * closed outline; or with the line's always; or its cap does.
   */
  readonly round: 'penIntoClosed' | 'onStart' | 'capOnStart';
  /**
   * The dashes of a closed outline begin with its last edge, less one that has come back to the
   * start; or with the edge that closes it, where it has not; or where it was begun.
   */
  readonly seam: 'lastEdge' | 'closingEdge' | 'firstPoint';
  /**
   * A shape's geometry is drawn in its box on whole pixels, an odd pen half of one on; or all of it is
   * stretched with that box; or moved; or each corner is on a pixel; or all but heads; or with no half;
   * or it lies where it is; or every pixel is all or none.
   */
  readonly grid:
    'box' | 'stretched' | 'moved' | 'corners' | 'headStays' | 'unmoved' | 'lies' | 'crisp';
  /**
   * Where its shape is turned by other than quarters a line lies where it is turned to, and is as wide as
   * it is written, but a pixel at least; or whole pixels wide; or its corners are on them all the same.
   */
  readonly turned: 'asWritten' | 'wholePen' | 'together';
  /**
   * A line one pixel wide with neither heads nor dashes is what a square on its corner sweeps, whatever
   * its cap and its join, but in a shape turned by other than halves; or it is a band as any other; or a
   * curve is; or swept with its cap; or a dashed one is swept too; or one with a head; or one turned any way.
   */
  readonly thin:
    'swept' | 'band' | 'straightOnly' | 'capped' | 'dashedToo' | 'headedToo' | 'turnedToo';
  /**
   * What shows through a line shows through all of it alike, its runs, dashes and heads one figure; or
   * through each path's; or each figure is over the last; or they are, but opaque and only then thinned.
   */
  readonly clear: 'once' | 'eachPath' | 'eachFigure' | 'layered';
  /**
   * A curve is halved until it bends a quarter of a pixel at most on either axis; or lies as near
   * its chord; or is not cut.
   */
  readonly curve: 'bend' | 'chord' | 'whole';
  /**
   * The arms of an open arrow meet as far from its point as its mitre is long, in whole hundredths
   * of a pen; or exactly.
   */
  readonly corner: 'hundredths' | 'exact';
  /**
   * An inset pen is to the right of a line before its shape is mirrored, its heads, dashes and square
   * caps those of one twice as wide; or to the right on the slide; or they are its own; or it is on the line.
   */
  readonly inset: 'right' | 'onSlide' | 'ownWidth' | 'centred';
  /**
   * On a closed outline it is to the right too, outside one that goes round to the left; or inside
   * either.
   */
  readonly side: 'right' | 'inside';
  /**
   * Where an inset line doubles back its two sides go straight across to each other; or are joined
   * as its join says.
   */
  readonly doubled: 'across' | 'joined';
  /**
   * An outline that turns one way at every corner, alone in its `a:path`, is larger each way of its shape by a
   * pixel, or by an inset pen that is less. The rivals: each way of the slide, its shape's box, always by a
   * pixel, its corners moved, only one that goes once round, every closed one, none.
   */
  readonly grown:
    'byPen' | 'onSlide' | 'inShape' | 'byPixel' | 'pushed' | 'onceRound' | 'everyClosed' | 'never';
  /**
   * An inset pen goes along the chords of its line, whose points are put on sixteenths of a pixel before it
   * is cut, as a thin line's are; or along those of the line as it lies; or along the curve itself.
   */
  readonly chords: 'ofKept' | 'ofLine' | 'uncut';
  /**
   * A curve is gone along in steps, how far each goes cut down to 1/1024 of a sixteenth of a pixel when it
   * is halved; or to 1/8192; or in exact numbers.
   */
  readonly steps: 'tenBits' | 'thirteenBits' | 'exact';
  /**
   * Under a round join both sides of a pen go straight on round a turn whose cosine is 0.99 or more; or round
   * one that puts their corner within a quarter of a pixel; or under any join; or round none.
   */
  readonly slight: 'byCosine' | 'byMitre' | 'anyJoin' | 'never';
  /**
   * A picture's border goes along the rings round its path (C15), each from its top and to the right, the
   * last to begin first, but on the line of a path that says it is flat; or on every line; or twice as wide
   * there, its outer half seen; or round each run as it is written; or first to last; or on no line.
   */
  readonly border: 'around' | 'onLine' | 'outerHalf' | 'eachRun' | 'topFirst' | 'flatToo';
  /**
   * A dash and a gap are a thousandth of the pen at least; or as long as they are written; or a thousandth
   * longer; or only what is under a round cap is; or a line with nothing for either is a solid one.
   */
  readonly least: 'thousandth' | 'written' | 'added' | 'roundOnly' | 'solid';
  /**
   * A round join of more than a quarter turn is cut into the fewest equal curves; or into quarters and the
   * rest, as an arc is (C15); or where it is level or upright.
   */
  readonly rounds: 'equal' | 'quarters' | 'axes';
}

export const WINNERS: Rules = {
  head: 'own',
  cut: 'inside',
  pen: 'twoPoints',
  turn: 'meets',
  order: 'headFirst',
  cap: 'roundOnly',
  join: 'mitre',
  dash: 'fromCut',
  short: 'gone',
  parts: 'openPaths',
  square: 'lineEnds',
  round: 'penIntoClosed',
  seam: 'lastEdge',
  grid: 'box',
  turned: 'asWritten',
  thin: 'swept',
  clear: 'eachPath',
  curve: 'bend',
  corner: 'hundredths',
  inset: 'right',
  side: 'right',
  doubled: 'across',
  grown: 'byPen',
  chords: 'ofKept',
  steps: 'tenBits',
  slight: 'byCosine',
  border: 'around',
  least: 'thousandth',
  rounds: 'equal',
};

export const RIVALS: { readonly [Q in Question]: readonly Rules[Q][] } = {
  head: ['oneTable', 'quarterNotch'],
  cut: ['tip', 'back', 'fixed'],
  pen: ['own', 'allTwo'],
  turn: ['tangent', 'farEdge', 'cut'],
  order: ['apart', 'tailFirst'],
  cap: ['kept', 'dropped'],
  join: ['asLine'],
  dash: ['fromTip'],
  short: ['stub'],
  parts: ['unstrokedToo', 'outermost', 'everyRun'],
  square: ['metEnds', 'everyDash', 'compensated', 'dropped'],
  round: ['onStart', 'capOnStart'],
  seam: ['closingEdge', 'firstPoint'],
  grid: ['stretched', 'moved', 'corners', 'headStays', 'unmoved', 'lies', 'crisp'],
  turned: ['wholePen', 'together'],
  thin: ['band', 'straightOnly', 'capped', 'dashedToo', 'headedToo', 'turnedToo'],
  clear: ['once', 'eachFigure', 'layered'],
  curve: ['chord', 'whole'],
  corner: ['exact'],
  inset: ['onSlide', 'ownWidth', 'centred'],
  side: ['inside'],
  doubled: ['joined'],
  grown: ['onSlide', 'inShape', 'byPixel', 'pushed', 'onceRound', 'everyClosed', 'never'],
  chords: ['ofLine', 'uncut'],
  steps: ['thirteenBits', 'exact'],
  slight: ['byMitre', 'anyJoin', 'never'],
  border: ['onLine', 'outerHalf', 'eachRun', 'topFirst', 'flatToo'],
  least: ['written', 'added', 'roundOnly', 'solid'],
  rounds: ['quarters', 'axes'],
};

/* -------------------------------------------------------------------------- */
/* heads                                                                      */
/* -------------------------------------------------------------------------- */

type BySize = Readonly<Record<EndSize, number>>;
const SIZE: BySize = { sm: 2, med: 3, lg: 5 };
const NOTCH: BySize = { sm: 1, med: 1, lg: 2 };
/** An open arrow's arms, along the line and to either side of it. */
const ARM_LENGTH: BySize = { sm: 2, med: 3, lg: 4.5 };
const ARM_SPREAD: BySize = { sm: 1.25, med: 1.75, lg: 2.5 };

/** A head by its points back from the line's end and to its side. */
interface Head extends Figure {
  /** How far short of its end the line stops. */
  readonly cut: number;
  /** How far back the line is asked for the way the head points. */
  readonly reach: number;
}

/** The pens of a head: the one it is sized from, and the one an open arrow is stroked with. */
export interface HeadPens {
  readonly size: number;
  readonly stroke: number;
}

/** The pens of a head on a line of width `w`, in points. */
function headPensOf(w: number, { pen }: Rules): HeadPens {
  const size = pen === 'own' ? w : Math.max(w, 2);
  return { size, stroke: pen === 'allTwo' ? size : w };
}

export function headOf(
  { type, len, w: across }: End,
  { size: pen, stroke }: HeadPens,
  join: Probe['join'],
  rules: Rules,
): Head {
  const length = SIZE[len] * pen;
  const half = (SIZE[across] * pen) / 2;
  const cutAt = (inside: number, back: number): number => {
    if (rules.cut === 'tip') return 0;
    if (rules.cut === 'fixed') return 2.5 * pen;
    return rules.cut === 'back' ? back : inside;
  };
  const reachOf = (meets: number, cut: number): number => {
    if (rules.turn === 'tangent') return 0.01;
    if (rules.turn === 'farEdge') return length;
    return rules.turn === 'cut' ? Math.max(cut, 0.01) : meets;
  };
  switch (type) {
    case 'triangle': {
      const cut = cutAt(length - pen / 2, length);
      const points: Point[] = [
        [0, 0],
        [length, half],
        [length, -half],
      ];
      return { points, kind: 'polygon', cut, reach: reachOf(length, cut) };
    }
    case 'stealth': {
      const notch = length - (rules.head === 'quarterNotch' ? length / 4 : NOTCH[len] * pen);
      const cut = cutAt(notch, length);
      const points: Point[] = [
        [0, 0],
        [length, half],
        [notch, 0],
        [length, -half],
      ];
      return { points, kind: 'polygon', cut, reach: reachOf(notch, cut) };
    }
    case 'diamond':
    case 'oval': {
      const points: Point[] = [
        [length / 2, 0],
        [0, half],
        [-length / 2, 0],
        [0, -half],
      ];
      const kind = type === 'diamond' ? 'polygon' : 'ellipse';
      return { points, kind, cut: 0, reach: reachOf(length / 2, 0) };
    }
    case 'arrow': {
      const own = rules.head !== 'oneTable';
      const [arm, spread] = own
        ? [ARM_LENGTH[len] * pen, ARM_SPREAD[across] * pen]
        : [length, half];
      const slant = Math.hypot(arm, spread);
      const [sin, cos] = [spread / slant, arm / slant];
      // The V's stroke comes to a mitred point at the line's end, so its corner is short of it.
      const mitre = stroke / 2 / sin;
      const corner =
        rules.corner === 'exact' ? mitre : (Math.round((mitre / stroke) * 100) * stroke) / 100;
      const outer: Point = [corner + arm - (stroke / 2) * sin, spread + (stroke / 2) * cos];
      const inner: Point = [corner + arm + (stroke / 2) * sin, spread - (stroke / 2) * cos];
      const mitred = rules.join === 'mitre' || join === 'miter';
      const points: Point[] = [
        [corner - (mitred ? mitre : stroke / 2), 0],
        ...[outer, inner].flatMap(([x, y]): Point[] => [
          [x, y],
          [x, -y],
        ]),
      ];
      const cut = cutAt(corner, length);
      return { points, kind: 'open', cut, reach: reachOf(corner, cut) };
    }
  }
}

/* -------------------------------------------------------------------------- */
/* lines                                                                      */
/* -------------------------------------------------------------------------- */

interface Run {
  readonly points: readonly Point[];
  readonly closed: boolean;
  readonly stroked: boolean;
  readonly flat?: boolean;
}

/** The corners of a box, to the right from its top left one. */
export const cornersOf = ({
  width,
  height,
}: {
  readonly width: number;
  readonly height: number;
}): readonly Point[] => [
  [0, 0],
  [width, 0],
  [width, height],
  [0, height],
];

/** The corners of a `bentConnector3` that ends at a point. */
export const elbow = ([x, y]: Point): readonly Point[] => [
  [0, 0],
  [x / 2, 0],
  [x / 2, y],
  [x, y],
];

/** How far along its tangents the control points of a quarter turn lie, in radii. */
const QUARTER = (4 / 3) * (Math.SQRT2 - 1);

/** A quarter of an ellipse about `middle`, from one of its axes to the other: a curve past its start. */
const quarterOf = ([x, y]: Point, [ax, ay]: Point, [bx, by]: Point): readonly Point[] => [
  [ax + (bx - x) * QUARTER, ay + (by - y) * QUARTER],
  [bx + (ax - x) * QUARTER, by + (ay - y) * QUARTER],
  [bx, by],
];

/** A straight stretch as a curve past its start, or nothing where it goes nowhere. */
const levelOf = ([ax, ay]: Point, [bx, by]: Point): readonly Point[] => {
  const on = (part: number): Point => [ax + (bx - ax) * part, ay + (by - ay) * part];
  return ax === bx && ay === by ? [] : [on(1 / 3), on(2 / 3), [bx, by]];
};

/**
 * A box with corners of these radii as its preset draws it, to the right from the left of its top
 * left one.
 */
function roundedBox([w, h]: Point, [rx, ry]: Point): readonly Point[] {
  const [right, low] = [w - rx, h - ry];
  return [
    [0, ry],
    ...quarterOf([rx, ry], [0, ry], [rx, 0]),
    ...levelOf([rx, 0], [right, 0]),
    ...quarterOf([right, ry], [right, 0], [w, ry]),
    ...levelOf([w, ry], [w, low]),
    ...quarterOf([right, low], [w, low], [right, h]),
    ...levelOf([right, h], [rx, h]),
    ...quarterOf([rx, low], [rx, h], [0, low]),
    ...levelOf([0, low], [0, ry]),
  ];
}

/** How round the corners of a `roundRect` are, in parts of its shorter side. */
const ROUND_RECT = 0.16667;

/** A curved track by its curves' own points, each one's end the next one's start; none for any other. */
export function curvesOf(track: Track): readonly Point[] {
  if (track.kind === 'curve') return [[0, 0], ...track.by, track.to];
  if (track.kind === 'oval') {
    const { width, height } = track;
    return roundedBox([width, height], [width / 2, height / 2]);
  }
  if (track.kind === 'rounded') {
    const { width, height } = track;
    const radius = Math.min(width, height) * ROUND_RECT;
    return roundedBox([width, height], [radius, radius]);
  }
  if (track.kind === 'swing') {
    const [x, y] = track.to;
    return [
      ...([[0, 0]] as const),
      ...([
        [x / 4, 0],
        [x / 2, y / 4],
        [x / 2, y / 2],
      ] as const),
      ...([
        [x / 2, (3 * y) / 4],
        [(3 * x) / 4, y],
        [x, y],
      ] as const),
    ];
  }
  if (track.kind !== 'arc') return [];
  const [rx, ry] = [track.width / 2, track.height / 2];
  return [
    [rx, 0],
    [rx + QUARTER * rx, 0],
    [2 * rx, ry - QUARTER * ry],
    [2 * rx, ry],
  ];
}

const CUTS: Readonly<Record<Rules['rounds'], Cut>> = {
  equal: equally,
  quarters: inQuarters,
  axes: atAxes,
};

/** How many pixels of the export whose figures are read are to a point. */
const EXPORTED = 2;
const CHORDS = halvedUntil(bendsLittle, (v) => v);

/** A line of curves by the ends of the chords that export cuts them into. */
function flattened(points: readonly Point[]): readonly Point[] {
  const [start = [0, 0], ...others] = points.map(([x, y]): Point => [x * EXPORTED, y * EXPORTED]);
  const ends = [start];
  for (let i = 0; i + 2 < others.length; i += 3) {
    const [from, near, far, to] = [ends.at(-1), others[i], others[i + 1], others[i + 2]];
    if (from && near && far && to) ends.push(...CHORDS([from, near, far, to]));
  }
  return ends.map(([x, y]) => [x / EXPORTED, y / EXPORTED]);
}

/** A track's paths, each of its runs flattened. */
function pathsOf(track: Track): readonly (readonly Run[])[] {
  if (track.kind === 'line')
    return [[{ points: [[0, 0], track.to], closed: false, stroked: true }]];
  if (track.kind === 'elbow') return [[{ points: elbow(track.to), closed: false, stroked: true }]];
  if (track.kind === 'arc') {
    const [rx, ry] = [track.width / 2, track.height / 2];
    const points = Array.from({ length: 721 }, (_, i): Point => {
      const angle = (i / 720) * (Math.PI / 2);
      return [rx + rx * Math.sin(angle), ry - ry * Math.cos(angle)];
    });
    return [[{ points, closed: false, stroked: true }]];
  }
  if (track.kind === 'box') {
    return [[{ points: cornersOf(track), closed: true, stroked: true }]];
  }
  if (track.kind === 'oval' || track.kind === 'rounded') {
    return [[{ points: flattened(curvesOf(track)), closed: true, stroked: true }]];
  }
  if (track.kind !== 'points') throw new Error(`a ${track.kind} is only read off its picture`);
  const runs = track.runs.map(({ points, closed, unstroked, flat }): Run => ({
    points,
    closed: closed === true,
    stroked: unstroked !== true,
    ...(flat === undefined ? {} : { flat }),
  }));
  return track.apart === true ? runs.map((run) => [run]) : [runs];
}

const apart = (a: Point, b: Point): number => Math.hypot(a[0] - b[0], a[1] - b[1]);
/** A point so far from one towards another, or the one where they are the same. */
const towards = (from: Point, to: Point, by: number): Point => {
  const length = apart(from, to);
  if (length === 0) return from;
  return [from[0] + ((to[0] - from[0]) / length) * by, from[1] + ((to[1] - from[1]) / length) * by];
};

/** Where a line first leaves a circle about its start, and the points it goes on to from there. */
function leaving(points: readonly Point[], reach: number): { at: Point; rest: Point[] } | null {
  const [tip] = points as readonly [Point];
  for (const [i, to] of points.entries()) {
    if (i === 0 || apart(tip, to) <= reach) continue;
    const from = points[i - 1] as Point;
    let [near, far] = [0, 1];
    const at = (t: number): Point => [
      from[0] + (to[0] - from[0]) * t,
      from[1] + (to[1] - from[1]) * t,
    ];
    for (let k = 0; k < 50; k++) {
      const middle = (near + far) / 2;
      if (apart(tip, at(middle)) > reach) far = middle;
      else near = middle;
    }
    return { at: at(far), rest: points.slice(i) };
  }
  return null;
}

/** One head on the start of a line: the way it points, and what it leaves of the line. */
interface Fitted {
  readonly placed: readonly Point[];
  readonly left: readonly Point[] | null;
}

function fit(points: readonly Point[], head: Head, rules: Rules): Fitted {
  const [tip] = points as readonly [Point];
  const left = leaving(points, head.reach);
  const from = left?.at ?? points.at(-1) ?? tip;
  const [bx, by] = towards([0, 0], [from[0] - tip[0], from[1] - tip[1]], 1);
  const placed = head.points.map(([back, side]): Point => [
    tip[0] + bx * back - by * side,
    tip[1] + by * back + bx * side,
  ]);
  if (left !== null) return { placed, left: [towards(tip, from, head.cut), ...left.rest] };
  if (rules.short === 'gone' || apart(tip, from) <= head.cut) return { placed, left: null };
  return { placed, left: [towards(tip, from, head.cut), from] };
}

const reversed = (points: readonly Point[] | null): readonly Point[] | null =>
  points === null ? null : points.toReversed();

/** Both ends of a line fitted, and what they leave of it. */
function fitBoth(
  line: readonly Point[],
  head: Head | null,
  tail: Head | null,
  rules: Rules,
): { atHead: Fitted | null; atTail: Fitted | null; left: readonly Point[] | null } {
  const onHead = (points: readonly Point[]): Fitted | null =>
    head === null ? null : fit(points, head, rules);
  const onTail = (points: readonly Point[]): Fitted | null =>
    tail === null ? null : fit(points.toReversed(), tail, rules);
  if (rules.order === 'tailFirst') {
    const atTail = onTail(line);
    const rest = atTail === null ? line : reversed(atTail.left);
    const atHead = onHead(rest ?? line);
    return { atHead, atTail, left: rest === null || atHead === null ? rest : atHead.left };
  }
  const atHead = onHead(line);
  const rest = atHead === null ? line : atHead.left;
  const atTail = onTail(rest === null || rules.order === 'apart' ? line : rest);
  return { atHead, atTail, left: rest === null || atTail === null ? rest : reversed(atTail.left) };
}

/**
 * The rectangle, or on a bend the two flat ends, of a pen along a line; `sure` of either or not.
 */
function strokeOf(
  points: readonly Point[],
  w: number,
  caps: readonly [start: Cap, end: Cap],
  sure: readonly [start: boolean, end: boolean] = [true, true],
): Figure {
  const corners = (from: Point, to: Point, cap: Cap): Point[] => {
    const at = cap === 'sq' ? towards(from, to, -w / 2) : from;
    const [ux, uy] = towards([0, 0], [to[0] - from[0], to[1] - from[1]], w / 2);
    const edge: Point[] = [
      [at[0] + uy, at[1] - ux],
      [at[0] - uy, at[1] + ux],
    ];
    return cap === 'rnd' ? [...edge, towards(from, to, -w / 2)] : edge;
  };
  const back = points.toReversed();
  const straight = caps.includes('rnd') ? 'capped' : 'polygon';
  return {
    points: [
      ...(sure[0] ? corners(points[0] as Point, points[1] as Point, caps[0]) : []),
      ...(sure[1] ? corners(back[0] as Point, back[1] as Point, caps[1]) : []),
    ],
    kind: points.length === 2 ? straight : 'bent',
  };
}

interface Dash {
  /** Its two ends, and the corners it goes round between them. */
  readonly points: readonly Point[];
  readonly first: boolean;
  /** How much of the line is left after it. */
  readonly rest: number;
}

/** The dashes along a line, `on` long and `off` apart. */
function dashed(points: readonly Point[], phase: number, on: number, off: number): readonly Dash[] {
  const corners = points.map((point, i) => ({
    point,
    at: points.slice(1, i + 1).reduce((sum, to, k) => sum + apart(points[k] as Point, to), 0),
  }));
  const length = corners.at(-1)?.at ?? 0;
  const place = (along: number): Point => {
    const i = Math.max(
      1,
      corners.findIndex(({ at }) => at >= along),
    );
    const [from, to] = [corners[i - 1], corners[i]] as [(typeof corners)[0], (typeof corners)[0]];
    return towards(from.point, to.point, along - from.at);
  };
  const out: Dash[] = [];
  for (let at = -phase; at < length; at += on + off) {
    const [a, b] = [Math.max(at, 0), Math.min(at + on, length)];
    if (b <= a) continue;
    const between = corners.filter((corner) => corner.at > a && corner.at < b);
    out.push({
      points: [place(a), ...between.map(({ point }) => point), place(b)],
      first: a === 0,
      rest: length - b,
    });
  }
  return out;
}

/** Each preset's dash and gap, in pens. */
const DASHES = { dash: [4, 3], sysDot: [1, 1] } as const;

/** The least a dash or a gap is, in pens. */
const LEAST = 0.001;

/** A dash and its gap, in pens, or nothing for a solid line. */
function dashOf({ dash }: Probe, { least }: Rules): readonly [on: number, off: number] | null {
  if (dash === undefined) return null;
  const [on, off] = typeof dash === 'string' ? DASHES[dash] : dash;
  if (least === 'solid' && Math.min(on, off) === 0) return null;
  if (least === 'thousandth') return [Math.max(on, LEAST), Math.max(off, LEAST)];
  return least === 'added' ? [on + LEAST, off + LEAST] : [on, off];
}

/** What a dashed line is painted as. */
function dashFigures(
  line: readonly Point[],
  of: {
    readonly probe: Probe;
    readonly dash: readonly [on: number, off: number];
    readonly caps: readonly [start: Cap, end: Cap];
    readonly phase: number;
    readonly closed: boolean;
  },
  { square, round }: Rules,
): readonly Figure[] {
  const { probe, dash, caps, phase, closed } = of;
  const { w } = probe;
  const [on, off] = dash;
  const written = probe.cap ?? 'flat';
  if (written === 'rnd') {
    const lead = { penIntoClosed: closed ? w : 0, onStart: 0, capOnStart: w / 2 }[round];
    return dashed(line, phase - lead, Math.max(on - 1, LEAST) * w, (off + 1) * w).map(
      ({ points }) => strokeOf(points, w, ['rnd', 'rnd']),
    );
  }
  const shorter = square === 'compensated' && written === 'sq' ? w : 0;
  const every = square === 'everyDash' || square === 'compensated';
  const capOf = (ends: boolean, cap: Cap): Cap => {
    if (square === 'dropped') return 'flat';
    return every ? written : ends ? cap : 'flat';
  };
  const near = square === 'metEnds' ? 0 : w / 2;
  return dashed(line, phase, on * w - shorter, off * w + shorter).map(({ points, first, rest }) =>
    strokeOf(points, w, [capOf(first, caps[0]), capOf(rest <= near, caps[1])]),
  );
}

/** Which way an outline goes round: over nought where it is to the right. */
const turning = (points: readonly Point[]): number =>
  points.reduce((sum, [x, y], i) => {
    const [nx, ny] = points[(i + 1) % points.length] as Point;
    return sum + x * ny - nx * y;
  }, 0);

/** A quarter of an EMF's pixel, in points. */
const NEAR = 72 / 600 / 4;

/** Round which turns both sides of a pen `w` wide go straight on. */
function slightUnder({ slight }: Rules, join: Join, w: number): Band['slight'] {
  const under: Readonly<Record<Rules['slight'], Band['slight']>> = {
    byCosine: (turned) => goesStraightOn(join, turned),
    byMitre: (turned) => join === 'round' && w / Math.cos(turned / 2) - w <= NEAR,
    anyJoin: (turned) => goesStraightOn('round', turned),
    never: () => false,
  };
  return under[slight];
}

/** What an inset line is painted as: a band along all of it, or along each of its dashes. */
function bandFigures(
  written: readonly Point[],
  of: {
    readonly probe: Probe;
    readonly dash: readonly [on: number, off: number] | null;
    readonly caps: readonly [start: Cap, end: Cap];
    readonly pen: number;
    readonly closed: boolean;
  },
  rules: Rules,
): readonly Figure[] {
  const { inset, side, doubled } = rules;
  const { probe, dash, caps, pen, closed } = of;
  const { w, join = 'round', flips = [] } = probe;
  const slight = slightUnder(rules, join, w);
  const mirrored = flips.length === 1 && inset !== 'onSlide';
  const beside = mirrored ? ([w, 0] as const) : ([0, w] as const);
  const sides = inset === 'centred' ? ([w / 2, w / 2] as const) : beside;
  const line = closed && side === 'inside' && turning(written) < 0 ? written.toReversed() : written;
  const round = closed && dash === null;
  const along = (points: readonly Point[], capped: readonly [Cap, Cap]): Figure => ({
    points,
    kind: 'band',
    band: {
      closed: round,
      sides,
      caps: capped,
      past: pen / 2,
      join,
      slight,
      doubled,
      cut: CUTS[rules.rounds],
    },
  });
  // A closed line comes back to where it was opened, which a band round all of it does by itself.
  if (dash === null) return [along(closed ? line.slice(1) : line, caps)];
  const [on, off] = dash;
  if (probe.cap === 'rnd') {
    return dashed(line, closed ? -pen : 0, Math.max(on - 1, LEAST) * pen, (off + 1) * pen).map(
      ({ points }) => along(points, ['rnd', 'rnd']),
    );
  }
  return dashed(line, 0, on * pen, off * pen).map(({ points, first, rest }) =>
    along(points, [first ? caps[0] : 'flat', rest <= pen / 2 ? caps[1] : 'flat']),
  );
}

/** A closed outline as one line, from where its dashes begin round to there again. */
function roundOf(points: readonly Point[], seam: Rules['seam']): readonly Point[] {
  const [first, last] = [points[0] as Point, points.at(-1) as Point];
  const back = apart(first, last) === 0;
  if (seam === 'firstPoint' || (seam === 'closingEdge' && back)) {
    return back ? points : [...points, first];
  }
  const corners = back ? points.slice(0, -1) : points;
  return [corners.at(-1) as Point, ...corners].filter(
    (point, i, all) => i === 0 || apart(point, all[i - 1] as Point) > 0,
  );
}

/** What a run has of a head and a tail. */
interface Ended {
  readonly head: boolean;
  readonly tail: boolean;
}

/** Which ends of each run of each path are drawn. */
function endedRuns(
  paths: readonly (readonly Run[])[],
  rules: Rules,
): readonly (readonly Ended[])[] {
  const open = paths.map((runs) =>
    runs.every(({ closed, stroked }) => !closed && (stroked || rules.parts === 'unstrokedToo')),
  );
  const [first, last] = [open.indexOf(true), open.lastIndexOf(true)];
  const runs = paths.flat().filter(({ stroked }) => stroked);
  return paths.map((path, i) =>
    path.map((run): Ended => {
      if (rules.parts === 'everyRun') return { head: !run.closed, tail: !run.closed };
      if (rules.parts === 'openPaths' || rules.parts === 'unstrokedToo') {
        return { head: open[i] === true && i === first, tail: open[i] === true && i === last };
      }
      return {
        head: !run.closed && run === runs[0],
        tail: !run.closed && run === runs.at(-1),
      };
    }),
  );
}

/** A run moved out by so much on its own, begun and gone round as it is written. */
function movedOut(run: Run, out: number): readonly Point[] {
  const { line } = lineOf(run);
  const beside = (way: readonly Point[]): readonly Point[] => sideOf(way, run.closed, out, BORDER);
  if (!run.closed) return [...beside(line), ...beside(line.toReversed())];
  if (turning(line) >= 0) return beside(line);
  const [first = [0, 0], ...rest] = line;
  const [start = first, ...others] = beside([first, ...rest.toReversed()]);
  return [start, ...others.toReversed()];
}

/** The runs a picture's border goes along, of those of one of its paths. */
function borderOf(runs: readonly Run[], w: number, { border }: Rules): readonly Run[] {
  const flat = border !== 'flatToo' && runs.some((run) => run.flat === true);
  if (flat || border === 'onLine' || border === 'outerHalf') return runs;
  const rings =
    border === 'eachRun' ? runs.map((run) => movedOut(run, w / 2)) : ringsAround(runs, w / 2);
  const inOrder = border === 'topFirst' ? rings.toReversed() : rings;
  return inOrder.map((points) => ({ points, closed: true, stroked: true }));
}

/** What each path of a probe is painted as: its line's own figures, and then its heads'. */
export function pathFigures(given: Probe, rules: Rules): readonly (readonly Figure[])[] {
  const isPicture = given.on === 'picture';
  const halved = isPicture && rules.border === 'outerHalf';
  const probe = halved ? { ...given, w: 2 * given.w } : given;
  const { join } = probe;
  const dash = dashOf(probe, rules);
  const inset = probe.algn === 'in' && !isPicture;
  const doubled = rules.inset === 'right' || rules.inset === 'onSlide';
  const w = inset && doubled ? 2 * probe.w : probe.w;
  const written = probe.cap ?? 'flat';
  const own = pathsOf(probe.track);
  const paths = isPicture ? own.map((runs) => borderOf(runs, w, rules)) : own;
  const ended = endedRuns(paths, rules);
  return paths.map((runs, i): Figure[] => {
    const lines: Figure[] = [];
    const heads: Figure[] = [];
    runs.forEach(({ points, closed, stroked }, k) => {
      if (!stroked) return;
      const at = ended[i]?.[k];
      const headed = (end: End): Head => headOf(end, headPensOf(w, rules), join, rules);
      const head = at?.head === true && probe.head ? headed(probe.head) : null;
      const tail = at?.tail === true && probe.tail ? headed(probe.tail) : null;
      const line = closed ? roundOf(points, rules.seam) : points;
      // A solid run without a head is a plain stroke, which only a picture shows.
      const plain = dash === null && head === null && tail === null;
      if (plain && !inset && !isPictured(probe)) return;
      const { atHead, atTail, left } = fitBoth(line, head, tail, rules);

      const capAt = (headed: boolean): Cap => {
        if (closed) return 'flat';
        if (!headed || rules.cap === 'kept') return written;
        return written === 'rnd' && rules.cap === 'roundOnly' ? 'rnd' : 'flat';
      };
      if (left !== null) {
        const caps = [capAt(atHead !== null), capAt(atTail !== null)] as const;
        const phase = rules.dash === 'fromTip' && atHead !== null ? (head?.cut ?? 0) : 0;
        if (inset) lines.push(...bandFigures(left, { probe, dash, caps, pen: w, closed }, rules));
        else if (dash !== null) {
          lines.push(...dashFigures(left, { probe, dash, caps, phase, closed }, rules));
        } else if (probe.cmpd === 'dbl') {
          for (const side of [-1, 1]) {
            const [from, to] = [left[0] as Point, left.at(-1) as Point];
            const shift = (p: Point): Point => [p[0], p[1] + (side * w) / 3];
            lines.push(strokeOf([shift(from), shift(to)], w / 3, caps));
          }
        } else if (left.length > 2 && isPictured(probe)) {
          // A picture shows what an EMF's figures leave out: how a line goes round its corners.
          const sides = [w / 2, w / 2] as const;
          const pen = {
            sides,
            past: w / 2,
            join: join ?? 'round',
            slight: slightUnder(rules, join ?? 'round', w),
            cut: CUTS[rules.rounds],
            doubled: rules.doubled,
          } as const;
          lines.push({ points: left, kind: 'band', band: { ...pen, closed: false, caps } });
        } else {
          // Under a head an arc's end is turned by the chords PowerPoint cuts the arc into.
          const seen = (of: Head | null): boolean =>
            of === null || probe.track.kind !== 'arc' || of.cut >= of.reach;
          lines.push(strokeOf(left, w, caps, [seen(head), seen(tail)]));
        }
      }
      for (const [fitted, of] of [
        [atHead, head],
        [atTail, tail],
      ] as const) {
        if (fitted !== null && of !== null) heads.push({ points: fitted.placed, kind: of.kind });
      }
    });
    return [...lines, ...heads];
  });
}

/**
 * A band by the corners its outline is sure to have, which of a turn round the line's own are its two
 * ends.
 */
function outlined(figure: Figure): Figure {
  const { points, band } = figure;
  if (band === undefined) return figure;
  const same = (v: number): number => v;
  return { points: bandOutline(points, band, same, ([, , , to]) => [to]), kind: 'bent' };
}

/** Where a probe's shape puts a point of its own: mirrored, and then turned about its middle. */
function placed({ track, flips = [], turn = 0 }: Probe): (point: Point) => Point {
  const [cx, cy] = extentOf(track);
  const angle = (turn * Math.PI) / 180;
  const [cos, sin] = [Math.cos(angle), Math.sin(angle)];
  return ([x, y]) => {
    const [dx, dy] = [
      (x - cx / 2) * (flips.includes('h') ? -1 : 1),
      (y - cy / 2) * (flips.includes('v') ? -1 : 1),
    ];
    return [cx / 2 + dx * cos - dy * sin, cy / 2 + dx * sin + dy * cos];
  };
}

/** What a probe is painted as, path by path. */
export const predict = (probe: Probe, rules: Rules): readonly Figure[] =>
  pathFigures(probe, rules)
    .flat()
    .map(outlined)
    .map((figure) => ({ ...figure, points: figure.points.map(placed(probe)) }));

/* -------------------------------------------------------------------------- */
/* comparing                                                                  */
/* -------------------------------------------------------------------------- */

/** How far two corners may sit apart and be one: the export draws on a 0.12 pt grid. */
const WITHIN = 0.13;

const among = (point: Point, points: readonly Point[]): boolean =>
  points.some(
    (other) => Math.max(...point.map((v, i) => Math.abs(v - (other[i] ?? NaN)))) <= WITHIN,
  );

const oneFigure = (seen: readonly Point[], { points, kind }: Figure): boolean =>
  points.every((point) => among(point, seen)) &&
  (kind !== 'polygon' || seen.every((point) => among(point, points)));

/** Whether a probe was painted as predicted: the same figures, in the same order. */
export const agrees = (
  seen: readonly (readonly Point[])[],
  predicted: readonly Figure[],
): boolean =>
  seen.length === predicted.length &&
  seen.every((points, i) => oneFigure(points, predicted[i] as Figure));

/** Whether two readings of a probe would be painted apart. */
export const differ = (a: readonly Figure[], b: readonly Figure[]): boolean =>
  a.length !== b.length ||
  a.some(({ points }, i) => !points.every((point) => among(point, b[i]?.points ?? [])));
