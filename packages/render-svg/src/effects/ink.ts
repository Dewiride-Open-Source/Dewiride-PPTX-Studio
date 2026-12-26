/**
 * The rectangle nodes paint in, by what they are written as: whatever a shape or a table draws, a
 * filter over it has the room for (C16).
 */

import type { Point } from '@pptx-studio/geometry';
import { MIN_PX_PER_PT, type Box } from '@pptx-studio/paint';

import { apart, curvesOf, SAME, wayTo } from '../line-ends/track.js';
import type { SvgElement } from '../node.js';
import type { Attrs } from '../paint.js';
import { EMU_PER_POINT } from '../transform.js';

/** Shows a rectangle a point, and as much round it as `by`. */
type Hold = (at: Point, by: number) => void;

const past = ({ x, y }: Point, way: Point, by: number): Point => ({
  x: x + way.x * by,
  y: y + way.y * by,
});

/* -------------------------------------------------------------------------- */
/* path data                                                                  */
/* -------------------------------------------------------------------------- */

/** A line by its corners and the points its curves are drawn towards, which lie round those. */
interface Run {
  readonly points: Point[];
  isCurved: boolean;
  closed: boolean;
}

const turnedBy = (degrees: number): ((point: Point) => Point) => {
  const angle = (degrees * Math.PI) / 180;
  const [cos, sin] = [Math.cos(angle), Math.sin(angle)];
  return ({ x, y }) => ({ x: x * cos - y * sin, y: x * sin + y * cos });
};

/** The points of an SVG arc, whose ellipse may be turned: it is read along its own axes. */
function arcPoints(start: Point, written: readonly number[]): readonly Point[] {
  const [rx = 0, ry = 0, turn = 0, large, sweep, x = 0, y = 0] = written;
  const [onto, back] = [turnedBy(-turn), turnedBy(turn)];
  const [from, to] = [onto(start), onto({ x, y })];
  const arc = { kind: 'arc', from, to, rx, ry, largeArc: large === 1, sweep: sweep === 1 } as const;
  return [...curvesOf(from, arc).flatMap(({ c1, c2, to: end }) => [c1, c2, end]), to].map(back);
}

/** The runs of path data as this package writes it: absolute, with a letter before every step. */
function runsOf(d: string): readonly Run[] {
  const runs: Run[] = [];
  let run: Run = { points: [], isCurved: false, closed: false };
  const begin = (...points: Point[]): void => {
    run = { points, isCurved: false, closed: false };
    runs.push(run);
  };
  for (const [, letter, written = ''] of d.matchAll(/([MLQCAZ])([^MLQCAZ]*)/g)) {
    // What follows a closed run without a move goes on from where that began.
    if (letter === 'M') begin();
    else if (run.closed) begin(...run.points.slice(0, 1));
    const numbers = written.split(' ').map(Number);
    if (letter === 'Z') run.closed = true;
    else if (letter === 'A') {
      run.points.push(...arcPoints(run.points.at(-1) ?? { x: 0, y: 0 }, numbers));
    } else {
      for (let i = 0; i < numbers.length; i += 2) {
        run.points.push({ x: numbers[i] ?? NaN, y: numbers[i + 1] ?? NaN });
      }
    }
    run.isCurved ||= letter === 'Q' || letter === 'C' || letter === 'A';
  }
  return runs;
}

/* -------------------------------------------------------------------------- */
/* strokes                                                                    */
/* -------------------------------------------------------------------------- */

/** Half the width of a node's stroke, or none where it has no stroke. */
function reachOf(attrs: Attrs): number {
  const { stroke = 'none', 'stroke-width': width = 1 } = attrs;
  if (stroke === 'none') return 0;
  // One that no transform scales is widest at the least scale there is.
  const unit = attrs['vector-effect'] === undefined ? 1 : EMU_PER_POINT / MIN_PX_PER_PT;
  return (Number(width) * unit) / 2;
}

/** A run's points, no two in a row the same. */
function cornersOf({ points, closed }: Run): readonly Point[] {
  const corners = points.filter((point, i) => {
    const before = points[i - 1];
    return before === undefined || apart(before, point) > SAME;
  });
  const [first, last] = [corners[0], corners.at(-1)];
  const returns = closed && corners.length > 1 && first !== undefined && last !== undefined;
  return returns && apart(first, last) <= SAME ? corners.slice(0, -1) : corners;
}

/** Shows how far a stroke reaches: to both sides of its run, and past its corners and its ends. */
function holdStroke(run: Run, out: number, attrs: Attrs, hold: Hold): void {
  const { 'stroke-linejoin': join = 'miter', 'stroke-linecap': cap = 'butt' } = attrs;
  const corners = cornersOf(run);
  corners.forEach((at, i) => {
    const before = corners[i - 1] ?? (run.closed ? corners.at(-1) : undefined);
    const after = corners[i + 1] ?? (run.closed ? corners[0] : undefined);
    const came = before === undefined ? null : wayTo(before, at);
    const goes = after === undefined ? null : wayTo(at, after);
    const toSides = (from: Point, { x, y }: Point): void => {
      hold(past(from, { x: -y, y: x }, out), 0);
      hold(past(from, { x: y, y: -x }, out), 0);
    };
    for (const way of [came, goes]) if (way !== null) toSides(at, way);
    if (run.isCurved || (came === null || goes === null ? cap : join) === 'round') hold(at, out);
    if (came !== null && goes !== null) {
      if (join !== 'miter') return;
      // Its two sides meet as many times `out` away as their ways are apart over the turn's sine.
      const tip = { x: came.x - goes.x, y: came.y - goes.y };
      const sine = Math.abs(came.x * goes.y - came.y * goes.x);
      const limit = Number(attrs['stroke-miterlimit'] ?? 4);
      const isPointed = sine > 0 && Math.hypot(tip.x, tip.y) <= limit * sine;
      if (isPointed) hold(past(at, tip, out / sine), 0);
    } else if (cap === 'square') {
      const way = came ?? (goes === null ? null : { x: -goes.x, y: -goes.y });
      // A line that goes nowhere is a square on the axes.
      if (way === null) hold(at, out);
      else toSides(past(at, way, out), way);
    }
  });
}

/* -------------------------------------------------------------------------- */
/* nodes                                                                      */
/* -------------------------------------------------------------------------- */

/** The rectangle nodes paint in, in their own space, or `null` where they paint nothing. */
export function inkOf(nodes: readonly SvgElement[]): Box | null {
  let [left, top, right, bottom] = [Infinity, Infinity, -Infinity, -Infinity];
  const paint = ({ tag, attrs, children }: SvgElement): void => {
    for (const child of children) if (child.kind === 'element') paint(child);
    const out = reachOf(attrs);
    if (attrs['fill'] === 'none' && out === 0) return;
    // A pen half a pixel over is all this package moves within a shape.
    const over = /^translate\((\S+) (\S+)\)$/.exec(String(attrs['transform']));
    const [dx, dy] = [Number(over?.[1] ?? 0), Number(over?.[2] ?? 0)];
    const hold: Hold = ({ x, y }, by) => {
      [left, top] = [Math.min(left, x + dx - by), Math.min(top, y + dy - by)];
      [right, bottom] = [Math.max(right, x + dx + by), Math.max(bottom, y + dy + by)];
    };
    if (tag === 'rect') {
      const [x, y] = [Number(attrs['x']), Number(attrs['y'])];
      hold({ x, y }, 0);
      hold({ x: x + Number(attrs['width']), y: y + Number(attrs['height']) }, 0);
    }
    if (tag !== 'path') return;
    for (const run of runsOf(String(attrs['d']))) {
      if (attrs['fill'] !== 'none') for (const point of run.points) hold(point, 0);
      if (out > 0) holdStroke(run, out, attrs, hold);
    }
  };
  nodes.forEach(paint);
  return left > right ? null : { x: left, y: top, w: right - left, h: bottom - top };
}
