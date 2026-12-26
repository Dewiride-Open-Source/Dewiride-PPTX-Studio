/**
 * Reads a slide's nodes back as the figures they paint, for comparing with an EMF of the same
 * slide.
 */

import type { SvgElement, SvgNode } from '../node.js';

export type Point = readonly [x: number, y: number];

/** One figure as painted: its colour, a ramp, or a text's letters, and its corners. */
export interface Figure {
  readonly ink: string;
  readonly corners: readonly Point[];
}

/** Whether two figures have the same corners, give or take `within` each way. */
export function alike(a: Figure, b: Figure, within: number): boolean {
  const near = ([x, y]: Point, [u, v]: Point): boolean =>
    Math.max(Math.abs(x - u), Math.abs(y - v)) <= within;
  return (
    a.corners.every((corner) => b.corners.some((other) => near(corner, other))) &&
    b.corners.every((corner) => a.corners.some((other) => near(corner, other)))
  );
}

/** The ink of anything a gradient is laid over, from left to right or downwards. */
export const RAMP = 'ramp';
export const RAMP_DOWN = 'ramp down';

/** Where a stroke or a dash of it stops: the end of its line, and the way out of it from there. */
export interface StrokeEnd {
  readonly at: Point;
  readonly out: Point;
  /** Half its width. */
  readonly half: number;
  readonly round: boolean;
}

/** The corners a flat end has, `past` the end of its line. */
export function flatEnd({ at: [x, y], out: [ux, uy], half }: StrokeEnd, past = 0): Point[] {
  const [ex, ey] = [x + ux * past, y + uy * past];
  return [
    [ex - uy * half, ey + ux * half],
    [ex + uy * half, ey - ux * half],
  ];
}

export type Place = (point: Point) => Point;

export const isElement = (node: SvgNode): node is SvgElement => node.kind === 'element';
const written = (value: unknown): string =>
  typeof value === 'string' || typeof value === 'number' ? String(value) : '';
export const numbers = (value: unknown): number[] =>
  (written(value).match(/-?\d+(\.\d+)?(e-?\d+)?/g) ?? []).map(Number);
const lettersOf = (node: SvgNode): string =>
  isElement(node) ? node.children.map(lettersOf).join('') : node.text;

/** What a `transform` does to a point, of the functions that keep a figure's corners square. */
export function placeOf(transform: unknown): Place {
  const steps = [...written(transform).matchAll(/(\w+)\(([^)]*)\)/g)].map(([, name, args]) => {
    const [a = 0, b = name === 'scale' ? a : 0] = numbers(args);
    if (name === 'translate') return ([x, y]: Point): Point => [x + a, y + b];
    if (name === 'scale') return ([x, y]: Point): Point => [x * a, y * b];
    if (name === 'rotate') {
      const [cos, sin] = [Math.cos((a * Math.PI) / 180), Math.sin((a * Math.PI) / 180)];
      return ([x, y]: Point): Point => [x * cos - y * sin, x * sin + y * cos];
    }
    throw new Error(`nothing here is drawn through ${String(name)}`);
  });
  return (point) => steps.reduceRight((at, step) => step(at), point);
}

/** One subpath, as the browser walks it. */
function walk(d: string): { readonly length: number; readonly at: (along: number) => Point } {
  const path = document.createElementNS('http://www.w3.org/2000/svg', 'path');
  path.setAttribute('d', d);
  return {
    length: path.getTotalLength(),
    at: (along) => {
      const { x, y } = path.getPointAtLength(along);
      return [x, y];
    },
  };
}

/**
 * How far along a line its direction is read over, in EMU: past what a coordinate is rounded to.
 */
const STEP = 2000;

const towards = ([x, y]: Point, [u, v]: Point): Point => {
  const length = Math.hypot(u - x, v - y);
  return [(u - x) / length, (v - y) / length];
};

/**
 * An outline's own corners: of an oval its four sides, of half a disc the box round it, and of any
 * other round the ends of its curves.
 */
function cornersIn(outline: string): readonly Point[] {
  if (outline.includes('A')) {
    const { length, at } = walk(outline);
    return [0, 1, 2, 3].map((quarter) => at((quarter * length) / 4));
  }
  const steps = [...outline.matchAll(/([MLC])([^A-Z]*)/g)].map(([, command, args]) => {
    const [x = NaN, y = NaN] = numbers(args).slice(-2);
    return { curved: command === 'C', to: [x, y] as const };
  });
  // Half a disc is two curves, which meet at its far side: as far out as it is half across.
  const rounds = steps.flatMap(({ curved, to: far }, i) => {
    const [from, next] = [steps[i - 1]?.to, steps[i + 1]];
    if (!curved || from === undefined || next?.curved !== true) return [];
    const { to } = next;
    const [dx, dy] = [far[0] - (from[0] + to[0]) / 2, far[1] - (from[1] + to[1]) / 2];
    const across = Math.hypot(to[0] - from[0], to[1] - from[1]);
    return Math.abs(Math.hypot(dx, dy) - across / 2) < 1 ? [{ from, to, dx, dy }] : [];
  });
  if (rounds.length === 0) return steps.map(({ to }) => to);
  return rounds.flatMap(({ from, to, dx, dy }): readonly Point[] => {
    const beyond = [from, to].map(([x, y]): Point => [x + dx, y + dy]);
    // A line lies on the flat side of its two rounds, where the fixture has no corner.
    return rounds.length === 1 ? [from, to, ...beyond] : beyond;
  });
}

interface Piece {
  readonly start: StrokeEnd;
  readonly end: StrokeEnd;
}

/** The figures of a slide's nodes in the order they are painted, in the slide's own units. */
export class FigureReader {
  private readonly defs: ReadonlyMap<unknown, SvgElement>;
  private readonly cornersOf: (end: StrokeEnd) => readonly Point[];

  /** `cornersOf` says which corners of a stroke's end the other side is known to hold. */
  constructor(svg: SvgElement, cornersOf: (end: StrokeEnd) => readonly Point[]) {
    const defs = svg.children.filter(isElement).find(({ tag }) => tag === 'defs');
    this.defs = new Map(defs?.children.filter(isElement).map((def) => [def.attrs['id'], def]));
    this.cornersOf = cornersOf;
  }

  private referred(reference: unknown): SvgElement | undefined {
    return this.defs.get(/^url\(#(.+)\)$/.exec(written(reference))?.[1]);
  }

  /**
   * A paint over the corners given: a gradient is laid from one end of its own vector to the other.
   */
  private inked(paint: unknown, corners: readonly Point[]): Figure {
    const gradient = this.referred(paint);
    if (gradient === undefined) return { ink: written(paint).slice(1), corners };
    const ends = (...names: string[]) => names.map((name) => Number(gradient.attrs[name]));
    const over = (axis: 0 | 1): readonly number[] => {
      const values = corners.map((corner) => corner[axis]);
      return [Math.min(...values), Math.max(...values)];
    };
    const spanOf = ([from = NaN, to = NaN]: readonly number[]): number => Math.abs(to - from);
    const [across, down] = [ends('x1', 'x2'), ends('y1', 'y2')];
    const isDown = spanOf(down) > spanOf(across);
    const [xs, ys] = isDown ? [over(0), down] : [across, over(1)];
    const box = xs.flatMap((x) => ys.map((y): Point => [x, y]));
    return { ink: isDown ? RAMP_DOWN : RAMP, corners: box };
  }

  /** The dashes of a stroke, or its subpaths where it has none. */
  private stroke({ attrs }: SvgElement): Figure[] {
    const half = Number(attrs['stroke-width']) / 2;
    const round = attrs['stroke-linecap'] === 'round';
    const past = attrs['stroke-linecap'] === 'square' ? half : 0;
    // The export lays a ramp over a whole line and shows it through its dashes.
    const ramp = this.referred(attrs['stroke']) !== undefined;
    const dashes = ramp ? [] : numbers(attrs['stroke-dasharray']);
    const phase = Number(attrs['stroke-dashoffset'] ?? 0);

    const pieces: Piece[] = [];
    for (const d of written(attrs['d']).split(/(?=M)/)) {
      const { length, at } = walk(d);
      const add = (from: number, to: number): void => {
        const [a, b] = [at(from), at(to)];
        const [back, on] = [towards(at(from + STEP), a), towards(at(to - STEP), b)];
        const reach = ([x, y]: Point, [u, v]: Point): Point => [x + u * past, y + v * past];
        pieces.push({
          start: { at: reach(a, back), out: back, half, round },
          end: { at: reach(b, on), out: on, half, round },
        });
      };
      if (dashes.length === 0) add(0, length);
      else {
        for (let k = 0, next = -phase; next < length; next += dashes[k++ % dashes.length] ?? NaN) {
          const to = Math.min(next + (dashes[k % dashes.length] ?? NaN), length);
          if (k % 2 === 0 && to > 0) add(Math.max(next, 0), to);
        }
      }
    }
    return joined(pieces).map(({ start, end }) =>
      this.inked(attrs['stroke'], [...this.cornersOf(start), ...this.cornersOf(end)]),
    );
  }

  /** Each outline by its corners, and an open head by its point and its arms' ends. */
  private outlines({ attrs }: SvgElement): Figure[] {
    const d = written(attrs['d']);
    if (attrs['data-head'] === 'open') {
      const [ax = 0, ay = 0, x = 0, y = 0, bx = 0, by = 0] = numbers(d);
      const half = Number(attrs['stroke-width']) / 2;
      const arms = [towards([x, y], [ax, ay]), towards([x, y], [bx, by])] as const;
      const [u, v] = [arms[0][0] + arms[1][0], arms[0][1] + arms[1][1]];
      const lean = Math.hypot(u, v) / 2;
      // Two arms turned back by an angle whose cosine is `lean` meet in a mitre past their corner.
      const mitre = half / Math.sqrt(1 - lean * lean);
      const point: Point = [x - (u / lean / 2) * mitre, y - (v / lean / 2) * mitre];
      const ends = [
        flatEnd({ at: [ax, ay], out: arms[0], half, round: true }),
        flatEnd({ at: [bx, by], out: arms[1], half, round: true }),
      ];
      return [this.inked(attrs['stroke'], [point, ...ends.flat()])];
    }
    return d.split(/(?=M)/).map((outline) => this.inked(attrs['fill'], cornersIn(outline)));
  }

  /** A filter here is a hard shadow: everything under it, in one colour, a step away. */
  private shadow(filter: unknown, of: readonly Figure[]): Figure[] {
    const parts = this.referred(filter)?.children.filter(isElement) ?? [];
    const flood = parts.find(({ tag }) => tag === 'feFlood')?.attrs['flood-color'];
    const offset = parts.find(({ tag }) => tag === 'feOffset')?.attrs;
    if (flood === undefined) return [];
    return of.map(({ corners }) => ({
      ink: written(flood).slice(1),
      corners: corners.map(([x, y]) => [x + Number(offset?.['dx']), y + Number(offset?.['dy'])]),
    }));
  }

  /** Every figure of a node in the order it is painted, in its parent's space. */
  figures(node: SvgNode): Figure[] {
    if (!isElement(node) || node.tag === 'defs') return [];
    const { tag, attrs, children } = node;
    if (attrs['data-text'] !== undefined) {
      const letters = lettersOf(node).trim();
      return letters === '' ? [] : [{ ink: letters, corners: [] }];
    }
    const own = (): Figure[] => {
      if (tag === 'path') {
        const open = attrs['data-head'] === 'open';
        return open || attrs['stroke'] === 'none' ? this.outlines(node) : this.stroke(node);
      }
      if (tag !== 'rect') return children.flatMap((child) => this.figures(child));
      const [x, y] = [Number(attrs['x']), Number(attrs['y'])];
      const [right, bottom] = [x + Number(attrs['width']), y + Number(attrs['height'])];
      const corners: Point[] = [
        [x, y],
        [right, y],
        [right, bottom],
        [x, bottom],
      ];
      return [this.inked(attrs['fill'], corners)];
    };
    const painted = own();
    const place = placeOf(attrs['transform']);
    return [...this.shadow(attrs['filter'], painted), ...painted].map((figure) => ({
      ...figure,
      corners: figure.corners.map(place),
    }));
  }
}

/**
 * Pieces that go straight on from one another as one: a square cap is part of the dash it
 * lengthens.
 */
function joined(pieces: readonly Piece[]): readonly Piece[] {
  const out: Piece[] = [];
  const meets = (end: StrokeEnd, start: StrokeEnd): boolean =>
    Math.hypot(end.at[0] - start.at[0], end.at[1] - start.at[1]) < 2 &&
    end.out[0] * start.out[0] + end.out[1] * start.out[1] < -0.999;
  for (const piece of pieces) {
    const before = out.findIndex(({ end }) => meets(end, piece.start));
    const after = out.findIndex(({ start }) => meets(piece.end, start));
    const [a, b] = [out[before], out[after]];
    if (a !== undefined) out[before] = { start: a.start, end: piece.end };
    else if (b !== undefined) out[after] = { start: piece.start, end: b.end };
    else out.push(piece);
  }
  return out;
}
