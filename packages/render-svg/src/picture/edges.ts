/**
 * Edges between whole numbers, cut until they meet at their ends alone. An edge also goes through
 * every corner it passes within half a unit of, which is what ends the cutting (Hobby 1999).
 */

import type { Point } from '@pptx-studio/geometry';

/** A line between two points, the upper one first, or the left one of two that are level. */
export interface Edge {
  readonly a: Point;
  readonly b: Point;
  /** How many more rings go from the first to the second than back. */
  readonly times: number;
}

export const isSame = (a: Point, b: Point): boolean => a.x === b.x && a.y === b.y;

/** Over nought where a point is to the right of the way from one to another, and under it to the left. */
export const aside = (from: Point, to: Point, { x, y }: Point): number =>
  (to.x - from.x) * (y - from.y) - (to.y - from.y) * (x - from.x);

export const edgeOf = (from: Point, to: Point, times: number): Edge =>
  from.y < to.y || (from.y === to.y && from.x < to.x)
    ? { a: from, b: to, times }
    : { a: to, b: from, times: -times };

/** Adds to the list a key has. */
export function addTo<K, V>(lists: Map<K, V[]>, key: K, value: V): void {
  const list = lists.get(key);
  if (list === undefined) lists.set(key, [value]);
  else list.push(value);
}

/** Edges from the top down, those between the same two points as one, and none that cancel out. */
function united(edges: readonly Edge[]): readonly Edge[] {
  const all = new Map<string, Edge>();
  for (const { a, b, times } of edges) {
    if (isSame(a, b)) continue;
    const key = [a.x, a.y, b.x, b.y].join(' ');
    all.set(key, { a, b, times: times + (all.get(key)?.times ?? 0) });
  }
  return [...all.values()].filter(({ times }) => times !== 0).toSorted((e, f) => e.a.y - f.a.y);
}

const isInBox = ({ a, b }: Edge, { x, y }: Point): boolean =>
  Math.min(a.x, b.x) <= x && x <= Math.max(a.x, b.x) && a.y <= y && y <= b.y;

/** The ends two edges share or have on each other, or the point nearest to where they cross. */
function meetings(e: Edge, f: Edge): readonly Point[] {
  const [ea, eb] = [aside(f.a, f.b, e.a), aside(f.a, f.b, e.b)];
  const [fa, fb] = [aside(e.a, e.b, f.a), aside(e.a, e.b, f.b)];
  if (ea * eb < 0 && fa * fb < 0) {
    const along = ea / (ea - eb);
    const at = (axis: keyof Point): number =>
      Math.round(e.a[axis] + (e.b[axis] - e.a[axis]) * along);
    return [{ x: at('x'), y: at('y') }];
  }
  return [e.a, e.b, f.a, f.b].filter(
    (point) =>
      aside(e.a, e.b, point) === 0 &&
      aside(f.a, f.b, point) === 0 &&
      isInBox(e, point) &&
      isInBox(f, point),
  );
}

/** Whether an edge goes through the square of one unit round a point, of whose sides two are its own. */
function goesThrough(edge: Edge, at: Point): boolean {
  const { a, b } = edge;
  const [dx, dy] = [b.x - a.x, b.y - a.y];
  const off = 2 * aside(a, b, at);
  return isInBox(edge, at) && (Math.abs(off) < Math.abs(dx) + dy || off === dx - dy);
}

/** What of an edge is in one upright strip, by heights it stays within there. */
interface Part {
  readonly edge: Edge;
  readonly top: number;
  readonly bottom: number;
}

/** Edges by the upright strips they are in, as wide as an edge is on average, from the top down. */
class Strips {
  readonly #wide: number;
  readonly #parts = new Map<number, Part[]>();

  constructor(edges: readonly Edge[]) {
    const total = edges.reduce((sum, { a, b }) => sum + Math.abs(b.x - a.x), 0);
    this.#wide = total / edges.length || 1;
    for (const edge of edges) this.#place(edge);
    for (const parts of this.#parts.values()) parts.sort((p, q) => p.top - q.top);
  }

  #place(edge: Edge): void {
    const { a, b } = edge;
    const [left, right] = [Math.min(a.x, b.x), Math.max(a.x, b.x)];
    const heightAt = (x: number): number =>
      a.y + ((Math.min(Math.max(x, left), right) - a.x) * (b.y - a.y)) / (b.x - a.x);
    const first = this.#stripOf(left);
    const more = this.#stripOf(right) - first;
    for (let i = 0; i <= more; i++) {
      // One unit more on every side holds what is within half of one of a corner there.
      const [from, to] = [(first + i) * this.#wide - 1, (first + i + 1) * this.#wide + 1];
      const [one, other] = left === right ? [a.y, b.y] : [heightAt(from), heightAt(to)];
      const [top, bottom] = [Math.min(one, other) - 1, Math.max(one, other) + 1];
      addTo(this.#parts, first + i, { edge, top, bottom });
    }
  }

  #stripOf(x: number): number {
    return Math.floor(x / this.#wide);
  }

  /** Edges that are near each other, two and two, some of them more than once. */
  *pairs(): Generator<readonly [Edge, Edge]> {
    for (const parts of this.#parts.values()) {
      for (const [i, { edge, bottom }] of parts.entries()) {
        for (let j = i + 1; j < parts.length; j++) {
          const other = parts[j];
          if (other === undefined || other.top > bottom) break;
          yield [edge, other.edge];
        }
      }
    }
  }

  /** Each edge with each of the points that are near it. */
  *near(points: readonly Point[]): Generator<readonly [Edge, Point]> {
    const held = new Map<number, Point[]>();
    for (const point of points) addTo(held, this.#stripOf(point.x), point);
    for (const [strip, all] of held) {
      const down = all.toSorted((p, q) => p.y - q.y || p.x - q.x);
      const each = down.filter((point, i) => i === 0 || !isSame(point, down[i - 1] ?? point));
      for (const { edge, top, bottom } of this.#parts.get(strip) ?? []) {
        for (let i = firstFrom(each, top); i < each.length; i++) {
          const point = each[i];
          if (point === undefined || point.y > bottom) break;
          yield [edge, point];
        }
      }
    }
  }
}

/** Which of some points, from the top down, is the first at a height or under it. */
function firstFrom(points: readonly Point[], height: number): number {
  let [low, high] = [0, points.length];
  while (low < high) {
    const middle = Math.floor((low + high) / 2);
    if ((points[middle]?.y ?? height) < height) low = middle + 1;
    else high = middle;
  }
  return low;
}

/** An edge as those between the points it is cut at, in the order it comes to them. */
function pieces(edge: Edge, cuts: readonly Point[]): readonly Edge[] {
  const { a, b, times } = edge;
  const on = ({ x, y }: Point): number => (x - a.x) * (b.x - a.x) + (y - a.y) * (b.y - a.y);
  const stops = [a, ...cuts.toSorted((p, q) => on(p) - on(q)), b];
  return stops.slice(1).map((to, i) => edgeOf(stops[i] ?? a, to, times));
}

/** Edges cut wherever they meet, until they meet at their ends alone. */
export function apart(edges: readonly Edge[]): readonly Edge[] {
  let all = united(edges);
  for (;;) {
    const strips = new Strips(all);
    const cuts = new Map<Edge, Point[]>();
    const cut = (edge: Edge, at: Point): void => {
      if (!isSame(edge.a, at) && !isSame(edge.b, at)) addTo(cuts, edge, at);
    };
    for (const [e, f] of strips.pairs()) {
      for (const at of meetings(e, f)) {
        cut(e, at);
        cut(f, at);
      }
    }
    if (cuts.size === 0) return all;
    const corners = [...all.flatMap(({ a, b }) => [a, b]), ...[...cuts.values()].flat()];
    for (const [edge, corner] of strips.near(corners)) {
      if (goesThrough(edge, corner)) cut(edge, corner);
    }
    // Every cut leaves two shorter edges between whole numbers, so there is a last one.
    all = united(all.flatMap((edge) => pieces(edge, cuts.get(edge) ?? [])));
  }
}
