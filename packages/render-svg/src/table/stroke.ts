/**
 * How one line of a table is drawn: the rails, dashes and caps of its pen are C11's, and which pixels
 * they take C12's (`corpus/ground-truth/table-borders/lines.json`, `table-pixels/`; ADR 0070).
 */

import {
  compoundRails,
  dashArray,
  devicePen,
  headPens,
  lineHead,
  MIN_FILLED_PEN,
  PEN_UNIT,
  type LineEnd,
  type LineHead,
  type ResolvedLine,
  type StrokeRail,
} from '@pptx-studio/paint';

import { apartFromEnds, dashesAlong, goingOn } from '../line-ends/dashes.js';
import { fitHeads, type Ends, type PlacedHead } from '../line-ends/fit.js';
import { headNode } from '../line-ends/head.js';
import { sweptAlong, wholePixel } from '../line-ends/pixels.js';
import { turnAbout } from '../line-ends/round.js';
import { endOf, type Stretch } from '../line-ends/track.js';
import { element, num, type SvgElement } from '../node.js';
import { asFill, asOne, inkAttributes, type Attrs } from '../paint.js';
import type { Box, Vec } from '../transform.js';

import type { PenRun } from './borders.js';
import { contextOf, type Canvas } from './canvas.js';
import { lineEdge, sampleCell, slantCorner, type PixelGrid } from './pixels.js';

/* -------------------------------------------------------------------------- */
/* along a run                                                                */
/* -------------------------------------------------------------------------- */

/** A run's own axes: how long it is, its direction, and the point so far along it and across it. */
interface Course {
  readonly length: number;
  readonly direction: Vec;
  /** Which way across it is over nought: 1 to the right of its direction, and -1 to the left. */
  readonly side: 1 | -1;
  readonly at: (along: number, across: number) => Vec;
}

function courseOf({ from, to, side }: Pick<PenRun, 'from' | 'to' | 'side'>): Course {
  const length = Math.hypot(to.x - from.x, to.y - from.y);
  const [ux, uy] = [(to.x - from.x) / length, (to.y - from.y) / length];
  return {
    length,
    direction: { x: ux, y: uy },
    side,
    at: (along, across) => ({
      x: from.x + ux * along - side * uy * across,
      y: from.y + uy * along + side * ux * across,
    }),
  };
}

/** What a run's paint is laid over: its band, or the box round a slanted one. */
function boxOfBand({ length, at }: Course, width: number): Box {
  const corners = [0, length].flatMap((s) => [at(s, -width / 2), at(s, width / 2)]);
  const xs = corners.map(({ x }) => x);
  const ys = corners.map(({ y }) => y);
  const [x, y] = [Math.min(...xs), Math.min(...ys)];
  return { x, y, cx: Math.max(...xs) - x, cy: Math.max(...ys) - y };
}

/** The head a pen has at an end of its line, if any. */
type HeadOf = (end: LineEnd | null) => LineHead | null;

/** A run with its heads on it. */
interface HeadedRun {
  /** What they leave of it, if anything. */
  readonly left: PenRun | null;
  readonly heads: readonly PlacedHead[];
  readonly ends: Ends;
}

const headsOf = ({ headEnd, tailEnd }: ResolvedLine, headOf: HeadOf): Ends => ({
  head: headOf(headEnd),
  tail: headOf(tailEnd),
});
const isBare = ({ head, tail }: Ends): boolean => head === null && tail === null;

/** A run cut short for its heads. */
function headed(run: PenRun, headOf: HeadOf): HeadedRun {
  const ends = headsOf(run.pen.line, headOf);
  if (isBare(ends)) return { left: run, heads: [], ends };
  const track = { start: run.from, steps: [{ kind: 'line', to: run.to } as const], closed: false };
  const { left, heads } = fitHeads(track, ends);
  return { left: left && { ...run, from: left.start, to: endOf(left) }, heads, ends };
}

/* -------------------------------------------------------------------------- */
/* pens                                                                       */
/* -------------------------------------------------------------------------- */

/**
 * How wide a pen a line is one side of, in its own widths: an inset one's dashes, caps and heads
 * are counted in twice its own (C11, `inset`).
 */
const pensOf = ({ algn }: ResolvedLine): 1 | 2 => (algn === 'in' ? 2 : 1);

/** The heads of a shape's line `drawn` wide, which are a diagonal's too (C12, `heads`). */
function shapeHeads(line: ResolvedLine, drawn: number, pxPerPt: number | null): HeadOf {
  const width = pensOf(line) * drawn;
  const pens = headPens(pensOf(line) * line.width, width, pxPerPt);
  return (end) => lineHead(end, pens, width);
}

/**
 * The heads of a plain border, sized from its pen as it is written: a filled one from two units at
 * least, though a line no wider than one stops for it as one does (C12, `heads` and `least`).
 */
function borderHeads(line: ResolvedLine): HeadOf {
  const pen = pensOf(line) * line.width;
  const filled = Math.max(pen, MIN_FILLED_PEN);
  const pens = { line: pen > PEN_UNIT ? filled : PEN_UNIT, filled };
  return (end) => {
    if (end?.type !== 'arrow') return lineHead(end, pens, pen);
    return pen === 0 ? null : lineHead(end, { line: pen, filled: pen }, pen);
  };
}

/** A pen as it is drawn along a run: its rails across it, and the stretches of it they cover. */
interface DrawnPen {
  readonly rails: readonly StrokeRail[];
  readonly stretches: readonly Stretch[];
  /** The whole pen, where half a disc of it closes both ends of every stretch. */
  readonly cover: StrokeRail | null;
  /** What the browser dashes the stretches with, and how far into that they begin. */
  readonly dashes: { readonly lengths: readonly number[]; readonly phase: number } | null;
}

/**
 * What a pen's dashes and its caps are counted in, and its cap: of an inset one with a gradient or
 * a pattern half its width, and none (C12, `brushInset`).
 */
function countedOf(line: ResolvedLine, width: number): { unit: number; cap: ResolvedLine['cap'] } {
  if (line.algn === 'in' && line.fill.type !== 'solid') return { unit: width / 2, cap: 'flat' };
  return { unit: pensOf(line) * width, cap: line.cap };
}

/**
 * What a pen draws along a run: what its cap adds where it has no head, and where its dashes fall.
 */
function pensAlong(
  line: ResolvedLine,
  { width, dashUnit }: Drawing,
  length: number,
  ends: Ends,
): readonly DrawnPen[] {
  // A pen of no width is one line, whatever its rails.
  const rails = compoundRails(width === 0 ? 'sng' : line.cmpd, width, line.algn);
  const { unit, cap } = countedOf(line, width);
  const lengths = line.dash === null ? [] : dashArray(line.dash, dashUnit ?? unit, cap);
  const whole = dashesAlong(length, []);
  const dashes = dashesAlong(length, lengths);
  const byBrowser = line.dash === null ? null : { lengths, phase: 0 };
  if (cap === 'rnd') {
    if (rails.length === 1) {
      return [{ rails, stretches: whole, cover: rails[0] ?? null, dashes: byBrowser }];
    }
    // Rails are rounded together, over all of the pen the line is a side of (C11, `cap` and
    // `inset`).
    const [cover = null] = compoundRails('sng', unit, 'ctr');
    return [{ rails, stretches: dashes, cover, dashes: null }];
  }
  const flat = { rails, cover: null };
  const past = cap === 'sq' ? unit / 2 : 0;
  const before = ends.head === null ? past : 0;
  const after = ends.tail === null ? past : 0;
  if (before === 0 && after === 0) return [{ ...flat, stretches: whole, dashes: byBrowser }];
  const { ends: capped, between } = apartFromEnds(
    goingOn(dashes, length, { before, after, within: after }),
  );
  const drawn = { ...flat, stretches: capped, dashes: null };
  if (between === null) return [drawn];
  return [drawn, { ...flat, stretches: [between], dashes: { lengths, phase: between.from } }];
}

/* -------------------------------------------------------------------------- */
/* figures                                                                    */
/* -------------------------------------------------------------------------- */

/** Where a point of a figure is drawn. */
type Place = (point: Vec) => Vec;

/** Where the points of a run's figures are drawn, by what they are the points of. */
interface Places {
  readonly flatEnd: Place;
  /** Of a side where it meets a curve or a point. */
  readonly side: Place;
  readonly bent: Place;
  /** Of what is stroked or curved about, which is kept only once it is an outline. */
  readonly middle: Place;
  /** Of a stroke the browser dashes, whose dashes fall where they may. */
  readonly dashed: Place;
}

/**
 * A level or an upright line has sides a browser weighs as PowerPoint does; everything else is
 * weighed alike in all.
 */
function placesOf(grid: PixelGrid | null, { x, y }: Vec): Places {
  type Edge = typeof lineEdge;
  const place =
    (across: Edge, along: Edge): Place =>
    (point) => ({
      x: (x === 0 ? across : along)(grid, 'x', point.x),
      y: (y === 0 ? across : along)(grid, 'y', point.y),
    });
  const square = x === 0 || y === 0;
  return {
    flatEnd: place(lineEdge, square ? lineEdge : slantCorner),
    side: place(lineEdge, slantCorner),
    bent: place(slantCorner, slantCorner),
    middle: place(sampleCell, sampleCell),
    dashed: place(lineEdge, sampleCell),
  };
}

const written = ({ x, y }: Vec): string => `${num(x)} ${num(y)}`;
const joined = (points: readonly Vec[]): string => points.map(written).join('L');
const closed = (points: readonly Vec[]): string => `M${joined(points)}Z`;

/** One rail over one stretch: its corners, in turn. */
function bandCorners({ at }: Course, stretch: Stretch, { offset, width }: StrokeRail): Vec[] {
  const [from, to] = [stretch.from - stretch.before, stretch.to + stretch.after];
  const [near, far] = [offset - width / 2, offset + width / 2];
  return [at(from, near), at(to, near), at(to, far), at(from, far)];
}

/** The round of half a disc past a point of a run, the way `way` leads (C12, `ends`). */
function halfDisc(
  { at, side }: Course,
  along: number,
  way: 1 | -1,
  { offset, width }: StrokeRail,
  bent: Place,
): string {
  const start = at(along, offset - (way * width) / 2);
  const curves = turnAbout(at(along, offset), start, side * Math.PI).map(
    ({ c1, c2, to }) => `C${[c1, c2, to].map((point) => written(bent(point))).join(' ')}`,
  );
  return `${written(bent(start))}${curves.join('')}`;
}

/**
 * One stretch under a round cap: a rail and its rounds are one figure, and several have theirs
 * together (C11, `cap`).
 */
function roundedOutlines(
  course: Course,
  rails: readonly StrokeRail[],
  stretch: Stretch,
  cover: StrokeRail,
  { side, bent }: Places,
): readonly string[] {
  const start = halfDisc(course, stretch.from, -1, cover, bent);
  const end = halfDisc(course, stretch.to, 1, cover, bent);
  const [first = [], ...others] = rails.map((rail) => bandCorners(course, stretch, rail).map(side));
  if (others.length === 0) {
    return [`M${joined(first.slice(0, 2))}L${end}L${joined(first.slice(2))}L${start}Z`];
  }
  return [...[first, ...others].map(closed), `M${start}Z`, `M${end}Z`];
}

/** Everything a pen with no dashes covers, as one path. */
function solidPath(course: Course, { rails, stretches, cover }: DrawnPen, places: Places): string {
  const outlines = stretches.flatMap((stretch) =>
    cover === null
      ? rails.map((rail) => closed(bandCorners(course, stretch, rail).map(places.flatEnd)))
      : roundedOutlines(course, rails, stretch, cover, places),
  );
  return outlines.join('');
}

/** A border one pixel wide, which ends in a point half a pixel long (C12, `ends`). */
function pointedPath({ length, at }: Course, pixel: number, places: Places): string {
  const half = pixel / 2;
  const end = (along: number, way: 1 | -1): readonly Vec[] => {
    const [first, last] = [at(along, -way * half), at(along, way * half)];
    const point = [first, at(along + way * half, 0), last].map(places.bent);
    return [places.side(first), ...point, places.side(last)];
  };
  return closed([...end(length, 1), ...end(0, -1)]);
}

/** A diagonal one pixel wide: what a pixel on its corner sweeps (C12, `hair`). */
function sweptPath({ length, at }: Course, pixel: Vec, { bent }: Places): string {
  const outlines = sweptAlong([at(0, 0), at(length, 0)], pixel);
  return outlines.map((outline) => closed(outline.map(bent))).join('');
}

/**
 * A rail as a stroke the browser dashes: along the middle of its sides, and as wide as they are
 * apart.
 */
function dashedRail(course: Course, { stretches }: DrawnPen, rail: StrokeRail, { dashed }: Places) {
  const middle = (a: Vec, b: Vec): Vec => ({ x: (a.x + b.x) / 2, y: (a.y + b.y) / 2 });
  let width = 0;
  const lines = stretches.map((one) => {
    const [a, b, c, d] = bandCorners(course, one, rail).map(dashed) as [Vec, Vec, Vec, Vec];
    width = Math.hypot(d.x - a.x, d.y - a.y);
    return `M${joined([middle(a, d), middle(b, c)])}`;
  });
  return { d: lines.join(''), width };
}

/* -------------------------------------------------------------------------- */
/* runs                                                                       */
/* -------------------------------------------------------------------------- */

/** How a run is drawn. */
interface Drawing {
  /** How wide its pen is; nought is one screen pixel, which no transform scales. */
  readonly width: number;
  readonly headOf: HeadOf;
  /** What its dashes are counted in, where its width does not say. */
  readonly dashUnit?: number;
  /** Whether nothing is seen of it but its heads. */
  readonly isUnseen?: boolean;
  /** The one figure it is where it is a pixel wide with no dashes and no heads. */
  readonly figure?: (course: Course, places: Places) => string;
}

/** A run's rails and its heads, a head over the end it is on. */
function runNodes(run: PenRun, drawing: Drawing, canvas: Canvas): readonly SvgElement[] {
  const { line, phClr } = run.pen;
  const { placed, defs, grid } = canvas;
  const { width, figure } = drawing;
  if (run.from.x === run.to.x && run.from.y === run.to.y) return [];
  const pen = pensOf(line) * width;
  const { left, heads, ends } = headed(run, drawing.headOf);
  const whole = courseOf(run);
  const over = boxOfBand(whole, line.width);
  const places = placesOf(grid, whole.direction);
  const paint = inkAttributes(line.fill, contextOf(canvas, phClr), over, placed.frame, defs);
  const hair = width === 0;
  const penOf = (ink: Attrs, of: number): Attrs => ({
    ...ink,
    'stroke-width': hair ? 1 : of,
    ...(hair ? { 'vector-effect': 'non-scaling-stroke' } : {}),
  });
  const railsOf = (course: Course, ink: Attrs): readonly SvgElement[] => {
    const filled = (d: string): SvgElement =>
      element('path', { d, ...asFill(ink), ...defs.ofDevice });
    if (figure !== undefined) return [filled(figure(course, places))];
    return pensAlong(line, drawing, course.length, ends).flatMap((drawn) => {
      const { rails, cover, dashes } = drawn;
      if (dashes === null && !hair) return [filled(solidPath(course, drawn, places))];
      return rails.map((rail) => {
        const stroke = dashedRail(course, drawn, rail, places);
        return element('path', {
          d: stroke.d,
          fill: 'none',
          ...penOf(ink, stroke.width),
          'stroke-linecap': cover === null ? 'butt' : 'round',
          'stroke-dasharray': dashes?.lengths.map((step) => num(step)).join(' '),
          'stroke-dashoffset': dashes === null || dashes.phase === 0 ? null : num(dashes.phase),
          ...defs.ofDevice,
        });
      });
    });
  };
  return asOne(paint, (ink) => [
    ...(left === null || drawing.isUnseen === true ? [] : railsOf(courseOf(left), ink)),
    ...heads.map((head) => headNode(head, penOf(ink, pen), places)),
  ]);
}

/* -------------------------------------------------------------------------- */
/* borders and diagonals                                                      */
/* -------------------------------------------------------------------------- */

/** Whether a line has one colour, and neither a gradient nor a pattern. */
export const isPlain = ({ pen }: PenRun): boolean => pen.line.fill.type === 'solid';

/** The widest a plain border is and still drawn one pixel wide, in pixels. */
const THIN = 1.5;
/** A millionth of a pixel, for a width that a scale's rounding put past `THIN`. */
const SLACK = 1e-6;

/** Drawn as wide as it is written, with the heads of a shape's line that wide. */
const asWritten = (line: ResolvedLine): Drawing => ({
  width: line.width,
  headOf: shapeHeads(line, line.width, null),
});

/**
 * A run where a shape's pen puts it: its ends whole pixels from the table's corner, and half a
 * pixel right and down where the pen is an odd number of them (F3; C12, `slant` and `brush`).
 */
function onWholePixels(run: PenRun, { grid, defs }: Canvas): PenRun {
  if (grid === null || defs.pxPerPt === null) return run;
  const { shift } = devicePen(run.pen.line.width, defs.pxPerPt);
  const place = ({ x, y }: Vec): Vec => ({
    x: wholePixel(x, grid.pixel.x, shift),
    y: wholePixel(y, grid.pixel.y, shift),
  });
  return { ...run, from: place(run.from), to: place(run.to) };
}

/** A border: a plain one lies where it is written, and any other as a diagonal does. */
export function borderNodes(run: PenRun, canvas: Canvas): readonly SvgElement[] {
  const { line } = run.pen;
  if (!isPlain(run)) return runNodes(onWholePixels(run, canvas), asWritten(line), canvas);
  const pixel = canvas.grid?.pixel[run.from.y === run.to.y ? 'y' : 'x'] ?? 0;
  const [pen, headOf] = [pensOf(line) * line.width, borderHeads(line)];
  if (line.dash !== null || !isBare(headsOf(line, headOf))) {
    if (pen <= PEN_UNIT) return leastNodes(run, headOf, pixel, canvas);
  } else if (pixel > 0 && pen <= (THIN + SLACK) * pixel) {
    const figure: Drawing['figure'] = (course, places) => pointedPath(course, pixel, places);
    return runNodes(run, { width: pixel, headOf, figure }, canvas);
  }
  return runNodes(run, { width: line.width, headOf }, canvas);
}

/**
 * A border with dashes or heads that is no wider than a unit: one pixel wide at any scale, or of an
 * inset pen its heads alone (C12, `least`).
 */
function leastNodes(
  run: PenRun,
  headOf: HeadOf,
  pixel: number,
  canvas: Canvas,
): readonly SvgElement[] {
  const { line } = run.pen;
  // Dashes finer than a screen pixel are none.
  const solid = { ...run, pen: { ...run.pen, line: { ...line, dash: null } } };
  const drawn = pixel === 0 ? solid : run;
  const drawing = { width: pixel, headOf, dashUnit: PEN_UNIT, isUnseen: line.algn === 'in' };
  return runNodes(drawn, drawing, canvas);
}

/**
 * A diagonal, which has a shape's pen: whole pixels of it, or as wide as it is written where it is
 * not plain.
 */
export function diagonalNodes(run: PenRun, canvas: Canvas): readonly SvgElement[] {
  const { grid, defs } = canvas;
  const { line } = run.pen;
  const drawn = onWholePixels(run, canvas);
  if (grid === null || defs.pxPerPt === null || !isPlain(run)) {
    return runNodes(drawn, asWritten(line), canvas);
  }
  const { width } = devicePen(line.width, defs.pxPerPt);
  const headOf = shapeHeads(line, width, defs.pxPerPt);
  // One with dashes, with heads or inset has the corners its pen gives it.
  const plain = line.dash === null && line.algn !== 'in' && isBare(headsOf(line, headOf));
  if (!plain || width >= THIN * grid.pixel.x) return runNodes(drawn, { width, headOf }, canvas);
  const figure: Drawing['figure'] = (course, places) => sweptPath(course, grid.pixel, places);
  return runNodes(drawn, { width, headOf, figure }, canvas);
}
