/**
 * A slide's nodes as PowerPoint's export would show them: each pixel weighed by its samples, where
 * a browser weighs it by area (C12, `corpus/ground-truth/table-pixels/`; ADR 0070).
 */

import {
  bandOutline,
  blankPicture,
  covered,
  equally,
  EXPORT_CHORDS,
  EXPORT_SAMPLING,
  goesStraightOn,
  halfTurn,
  halvedUntil,
  kept,
  quarterTurn,
  type Band,
  type Cap,
  type Chords,
  type Ink,
  type Keep,
  type Polygon,
  type Sampling,
} from '../../../../tools/ground-truth/lib/raster.js';
import type { SvgElement, SvgNode } from '../node.js';

import { isElement, numbers, placeOf, type Place, type Point } from './figures.js';
import type { PixelBox } from './raster.js';

/** One node's own shape, in the export's pixels. */
interface Figure {
  readonly polygons: readonly Polygon[];
  /** What is counted of a pixel, where that is not the export's samples. */
  readonly sampling?: Sampling;
  /** Whether it goes on from the figure before it. */
  readonly isMore?: boolean;
}

/** Figures laid over one another and then on the slide as one. */
export interface Layer {
  readonly figures: readonly Figure[];
  readonly ink: Ink;
}

/**
 * Layers with all of a line in one figure, as PowerPoint fills it: a pixel that two parts of it
 * share tells that from one part over another.
 */
export function wholeLines(layers: readonly Layer[]): readonly Layer[] {
  const whole: { figures: Figure[]; ink: Ink }[] = [];
  for (const { figures, ink } of layers) {
    if (!figures[0]?.isMore) whole.push({ figures: [], ink });
    for (const figure of figures) {
      const on = whole.at(-1)?.figures ?? [];
      const before = figure.isMore ? on.pop() : undefined;
      on.push({ ...before, polygons: [...(before?.polygons ?? []), ...figure.polygons] });
    }
  }
  return whole;
}

/** `crispEdges`: a pixel is all or none, by its middle, which an edge on it is short of. */
const CRISP: Sampling = { across: 1, down: 1, inset: 0.5 - 1 / 4096 };

/**
 * From a sample to the middle of the cell it stands for, in pixels: a table's lines are drawn that
 * far on.
 */
export const HALF_CELL: Point = [1 / 16, 1 / 8];

/** How a slide's figures are read. */
export interface Reading {
  /** How far past where the export has it a figure is drawn, in pixels. */
  readonly on: Point;
  readonly keep: Keep;
  readonly chords: Chords;
}
const EXPORTED: Reading = { on: [0, 0], keep: kept, chords: EXPORT_CHORDS };

const same: Keep = (v) => v;
/** As a browser draws them: where their numbers say, and with curves for curves. */
export const AS_WRITTEN: Partial<Reading> = {
  keep: same,
  chords: halvedUntil(([[ax, ay], , , [bx, by]]) => Math.hypot(bx - ax, by - ay) < 1 / 8, same),
};

/** Where a node's own points are drawn, and how they are kept. */
interface Drawing extends Pick<Reading, 'keep' | 'chords'> {
  readonly place: Place;
  /** Pixels to a unit of the node's own. */
  readonly scale: number;
}

const keptBy =
  (keep: Keep): Place =>
  ([x, y]) => [keep(x), keep(y)];

const QUARTERS = [
  [1, 0],
  [0, 1],
  [-1, 0],
  [0, -1],
  [1, 0],
] as const;

/** An oval, which is two arcs of half a turn from one end of its length to the other. */
function ovalOf(d: string, { place, keep, chords }: Drawing): Polygon {
  const [x = NaN, y = NaN, along = NaN, across = NaN, turn = NaN, , , u = NaN, v = NaN] =
    numbers(d);
  const [cos, sin] = [Math.cos((turn * Math.PI) / 180), Math.sin((turn * Math.PI) / 180)];
  const at = (a: number, b: number): Point =>
    place([
      (x + u) / 2 + cos * a * along - sin * b * across,
      (y + v) / 2 + sin * a * along + cos * b * across,
    ]);
  return QUARTERS.slice(1).flatMap(([a, b], i) => {
    const [c, e] = QUARTERS[i] ?? [NaN, NaN];
    return quarterTurn(at(0, 0), at(c, e), at(a, b), keep, chords);
  });
}

/** An open arrow stroked round its ends and to a point at its corner. */
function openArrowOf(
  { attrs }: SvgElement,
  { place, keep, chords, scale }: Drawing,
): readonly Polygon[] {
  const [ax = NaN, ay = NaN, x = NaN, y = NaN, bx = NaN, by = NaN] = numbers(attrs['d']);
  const half = (Number(attrs['stroke-width']) / 2) * scale;
  const [one, corner, other] = [place([ax, ay]), place([x, y]), place([bx, by])];
  const on = ([u, v]: Point, [dx, dy]: Point, by: number): Point => [u + dx * by, v + dy * by];
  const way = (to: Point): Point => {
    const length = Math.hypot(to[0] - corner[0], to[1] - corner[1]);
    return [(to[0] - corner[0]) / length, (to[1] - corner[1]) / length];
  };
  const [u, v] = [way(one), way(other)];
  // Two arms with this much between them meet in a point so far past their corner.
  const between = Math.hypot(u[0] + v[0], u[1] + v[1]) / 2;
  const forward: Point = [-(u[0] + v[0]) / 2 / between, -(u[1] + v[1]) / 2 / between];
  const point = on(corner, forward, half / Math.sqrt(1 - between * between));
  const arms: readonly (readonly [end: Point, own: Point, opposite: Point])[] = [
    [one, u, v],
    [other, v, u],
  ];
  return arms.flatMap(([end, own, opposite]) => {
    const [[dx, dy], [ox, oy]] = [own, opposite];
    const aside: Point = dx * oy - dy * ox > 0 ? [dy, -dx] : [-dy, dx];
    const round = halfTurn(end, Math.atan2(dy, dx), half, keep, chords);
    const outer = on(end, aside, half);
    const inner = on(end, aside, -half);
    const turned = aside[0] * dy - aside[1] * dx > 0 ? round.toReversed() : round;
    return [
      [outer, point, corner, end],
      [...turned, outer, corner, on(corner, aside, -half), inner],
    ].map((polygon) => polygon.map(keptBy(keep)));
  });
}

/**
 * Outlines as one, there and back between them, so that a fill winds about all of them together.
 */
const together = (outlines: readonly Polygon[]): Polygon => {
  const home = outlines[0]?.[0];
  return home === undefined ? [] : outlines.flatMap((one) => [...one, ...one.slice(0, 1), home]);
};

/** What a filled path covers, with each of its curves cut into the export's chords. */
function outlineOf(d: string, drawing: Drawing): Polygon {
  if (d.includes('A')) return ovalOf(d, drawing);
  const { place, keep, chords } = drawing;
  const keptAt = keptBy(keep);
  const outlines: Point[][] = [];
  for (const [, command, args] of d.matchAll(/([A-Z])([^A-Z]*)/g)) {
    const at = numbers(args);
    const points = at.flatMap((x, i): Point[] =>
      i % 2 === 0 ? [keptAt(place([x, at[i + 1] ?? NaN]))] : [],
    );
    const [a, b, c] = points;
    const last = outlines.at(-1);
    const from = last?.at(-1);
    if (command === 'M') outlines.push(points);
    else if (command === 'L') last?.push(...points);
    else if (command === 'C' && from && a && b && c) last?.push(...chords([from, a, b, c]));
    else if (command !== 'Z') throw new Error(`no outline here has "${String(command)}"`);
  }
  return together(outlines);
}

const CAPS: Readonly<Record<string, Cap>> = { butt: 'flat', round: 'rnd', square: 'sq' };
const JOINS: Readonly<Record<string, Band['join']>> = {
  round: 'round',
  bevel: 'bevel',
  miter: 'miter',
};

/** The stretches of a straight line that its dashes draw, by where they begin and end on it. */
function dashesOf(line: Polygon, dashes: readonly number[], phase: number): readonly Polygon[] {
  const [a = [NaN, NaN], b = [NaN, NaN], ...more] = line;
  if (more.length > 0) throw new Error('no dashed stroke here bends');
  const length = Math.hypot(b[0] - a[0], b[1] - a[1]);
  const on = (along: number): Point => [
    a[0] + ((b[0] - a[0]) * along) / length,
    a[1] + ((b[1] - a[1]) * along) / length,
  ];
  const drawn: Polygon[] = [];
  for (let k = 0, next = -phase; next < length; next += dashes[k++ % dashes.length] ?? NaN) {
    const to = Math.min(next + (dashes[k % dashes.length] ?? NaN), length);
    if (k % 2 === 0 && to > Math.max(next, 0)) drawn.push([on(Math.max(next, 0)), on(to)]);
  }
  return drawn;
}

/** What a stroke covers of a line of straight legs: each of its dashes, or all of it. */
function strokedOf(node: SvgElement, drawing: Drawing): readonly Polygon[] {
  const { attrs } = node;
  if (attrs['data-head'] === 'open') return openArrowOf(node, drawing);
  const { place, keep, chords, scale } = drawing;
  // A hairline is a pixel wide at every scale.
  const unscaled = attrs['vector-effect'] === 'non-scaling-stroke' ? scale : 1;
  const half = (Number(attrs['stroke-width']) / unscaled / 2) * scale;
  // What SVG strokes with where nothing is said.
  const cap = CAPS[String(attrs['stroke-linecap'] ?? 'butt')];
  const join = JOINS[String(attrs['stroke-linejoin'] ?? 'miter')];
  const d = String(attrs['d']);
  if (cap === undefined || join === undefined || !/^[MLZ\d\s.e-]*$/.test(d)) {
    throw new Error(`no stroke here is ${JSON.stringify(attrs)}`);
  }
  const dashes = numbers(attrs['stroke-dasharray']).map((length) => length * scale);
  const phase = Number(attrs['stroke-dashoffset'] ?? 0) * scale;
  return d.split(/(?=M)/).flatMap((run) => {
    const at = numbers(run);
    const line = at.flatMap((x, i) => (i % 2 === 0 ? [place([x, at[i + 1] ?? NaN])] : []));
    const pen: Band = {
      ...{ closed: run.endsWith('Z'), sides: [half, half], caps: [cap, cap] },
      ...{ past: half, join, doubled: 'across', cut: equally },
      slight: (turned) => goesStraightOn(join, turned),
    };
    const drawn = dashes.length === 0 ? [line] : dashesOf(line, dashes, phase);
    return drawn.map((one) => bandOutline(one, pen, keep, chords).map(keptBy(keep)));
  });
}

/**
 * What a slide paints when it is drawn `width` pixels wide, in order: as PowerPoint exports it
 * unless said.
 */
export function layersOf(
  svg: SvgElement,
  width: number,
  reading: Partial<Reading> = {},
): readonly Layer[] {
  const { on, keep, chords } = { ...EXPORTED, ...reading };
  const [, , cx = NaN] = numbers(svg.attrs['viewBox']);
  const scale = width / cx;
  const defs = new Map<unknown, SvgElement>();
  /** A paint's grey, which a gradient or a pattern here has throughout. */
  const inkOf = (written: unknown, opacity: unknown): Ink => {
    const server = defs.get(/^url\(#(.+)\)$/.exec(String(written))?.[1]);
    const color = /#[0-9a-f]{4}([0-9a-f]{2})/i.exec(
      server ? JSON.stringify(server) : String(written),
    );
    return { level: parseInt(color?.[1] ?? '', 16), alpha: Number(opacity ?? 1) };
  };
  const walk = (node: SvgNode, outer: Place): readonly Layer[] => {
    if (!isElement(node) || node.attrs['data-text'] !== undefined) return [];
    const { tag, attrs, children } = node;
    if (tag === 'defs') {
      for (const def of children.filter(isElement)) defs.set(def.attrs['id'], def);
      return [];
    }
    const own = placeOf(attrs['transform']);
    const place: Place = (point) => outer(own(point));
    if (tag === 'rect') {
      const [x, y] = [Number(attrs['x']), Number(attrs['y'])];
      const [right, bottom] = [x + Number(attrs['width']), y + Number(attrs['height'])];
      const corners: Point[] = [
        [x, y],
        [right, y],
        [right, bottom],
        [x, bottom],
      ];
      const polygons = [corners.map((corner) => keptBy(keep)(place(corner)))];
      return [{ figures: [{ polygons }], ink: inkOf(attrs['fill'], attrs['fill-opacity']) }];
    }
    if (tag !== 'path') {
      const within = children.flatMap((child) => walk(child, place));
      const [first] = within;
      if (attrs['opacity'] === undefined || first === undefined) return within;
      // A group is laid down as one, and all in one here is of one ink.
      const ink = { ...first.ink, alpha: Number(attrs['opacity']) };
      return [{ figures: within.flatMap(({ figures }) => figures), ink }];
    }
    const { fill, stroke } = attrs;
    const [filled, inked] = [fill, stroke].map((ink) => ink !== undefined && ink !== 'none');
    const stroked = inked && attrs['stroke-width'] !== 0;
    const crisp = attrs['shape-rendering'] === 'crispEdges';
    const drawing = { place, keep: crisp ? same : keep, chords, scale };
    // A head, or dashes that begin after one a cap lengthens.
    const isMore = (attrs['data-head'] ?? attrs['stroke-dashoffset'] ?? null) !== null;
    const layerOf = (polygons: readonly Polygon[], ink: Ink): Layer => ({
      figures: [{ polygons, isMore, ...(crisp ? { sampling: CRISP } : {}) }],
      ink,
    });
    const layers: Layer[] = [];
    if (filled) {
      const outline = outlineOf(String(attrs['d']), drawing);
      layers.push(layerOf([outline], inkOf(fill, attrs['fill-opacity'])));
    }
    if (stroked) {
      layers.push(layerOf(strokedOf(node, drawing), inkOf(stroke, attrs['stroke-opacity'])));
    }
    return layers;
  };
  const [right, down] = on;
  return svg.children.flatMap((child) =>
    walk(child, ([x, y]) => [x * scale - right, y * scale - down]),
  );
}

/** The greys of a box of pixels, row by row. */
export function sampled(
  layers: readonly Layer[],
  [left, top, right, bottom]: PixelBox,
  by: Sampling = EXPORT_SAMPLING,
): readonly number[] {
  const page = blankPicture(left, top, right, bottom);
  for (const { figures, ink } of layers) {
    const shares = new Map<number, number>();
    for (const { polygons, sampling } of figures) {
      for (const [i, share] of covered(polygons, page, sampling ?? by)) {
        const under = shares.get(i) ?? 0;
        shares.set(i, under + share - under * share);
      }
    }
    for (const [i, share] of shares) {
      const hidden = share * ink.alpha;
      page.grey[i] = (page.grey[i] ?? 0) * (1 - hidden) + ink.level * hidden;
    }
  }
  return [...page.grey];
}
