/**
 * What is round of a line, as PowerPoint draws it: cubic curves of a quarter turn or less, and the
 * chords it cuts them into (C13, `curve`, `rounds`; C15, `arcs`; ADR 0071).
 */

import type { PathSegment, Point } from '@pptx-studio/geometry';

import type { Vec } from '../transform.js';

export type Cubic = Extract<PathSegment, { readonly kind: 'cubic' }>;

const QUARTER = Math.PI / 2;

/** How many quarter turns a turn takes, where one that arithmetic left a little over is one. */
const quartersIn = (by: number): number => Math.max(1, Math.ceil(Math.abs(by) / QUARTER - 1e-9));

/** Curves about `centre` from `start`, each to an angle from it in radians to the right. */
function curvesAbout(centre: Point, start: Point, angles: readonly number[]): readonly Cubic[] {
  const [ax, ay] = [start.x - centre.x, start.y - centre.y];
  /** A point of the circle, and one so many radii ahead of it along its tangent. */
  const on = (angle: number, ahead: number): Point => {
    const [cos, sin] = [Math.cos(angle), Math.sin(angle)];
    const [x, y] = [ax * cos - ay * sin, ax * sin + ay * cos];
    return { x: centre.x + x - y * ahead, y: centre.y + y + x * ahead };
  };
  return angles.map((to, i) => {
    const from = angles[i - 1] ?? 0;
    const handle = (4 / 3) * Math.tan((to - from) / 4);
    return { kind: 'cubic', c1: on(from, handle), c2: on(to, -handle), to: on(to, 0) };
  });
}

/** An arc about `centre` from `start`: a curve for every quarter turn, and one for the rest. */
export function arcAbout(centre: Point, start: Point, by: number): readonly Cubic[] {
  const whole = quartersIn(by) - 1;
  const quarters = Array.from({ length: whole }, (_, i) => (i + 1) * QUARTER * Math.sign(by));
  return curvesAbout(centre, start, [...quarters, by]);
}

/** A round join or cap about `centre` from `start`: as few curves as do, each as long. */
export function turnAbout(centre: Point, start: Point, by: number): readonly Cubic[] {
  const parts = quartersIn(by);
  const angles = Array.from({ length: parts }, (_, i) => (by * (i + 1)) / parts);
  return curvesAbout(centre, start, angles);
}

/** What a step along a shape's own axes comes to in pixels of the slide, across and down. */
export type InPixels = (step: Vec) => Vec;

/** The most a curve bends, in pixels, and is drawn as one chord (C13, `curve`). */
const BEND = 1 / 4;

/** The most times a curve is halved, which one that bends 262,144 pixels asks for. */
const HALVINGS = 10;

const midway = (a: Point, b: Point): Point => ({ x: (a.x + b.x) / 2, y: (a.y + b.y) / 2 });

/** The ends of the chords PowerPoint cuts a curve into. */
export function chordsOf(
  from: Point,
  { c1, c2, to }: Omit<Cubic, 'kind'>,
  inPixels: InPixels,
  halvings = HALVINGS,
): readonly Point[] {
  const bends = (a: Point, b: Point, c: Point): boolean => {
    const { x, y } = inPixels({ x: a.x - 2 * b.x + c.x, y: a.y - 2 * b.y + c.y });
    return Math.max(Math.abs(x), Math.abs(y)) > BEND;
  };
  if (halvings === 0 || (!bends(from, c1, c2) && !bends(c1, c2, to))) return [to];
  const [a, b, c] = [midway(from, c1), midway(c1, c2), midway(c2, to)];
  const [d, e] = [midway(a, b), midway(b, c)];
  const middle = midway(d, e);
  return [
    ...chordsOf(from, { c1: a, c2: d, to: middle }, inPixels, halvings - 1),
    ...chordsOf(middle, { c1: e, c2: c, to }, inPixels, halvings - 1),
  ];
}
