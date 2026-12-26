/**
 * `a:effectLst` - shadows, glow, soft edges and blur, which all blur by one Gaussian: a radius is three of
 * its deviations wherever it is written (ADR 0023; C4, `corpus/ground-truth/lines.json`; C16,
 * `effects.json`).
 */

import { PaintError } from './errors.js';
import type { Color } from './types.js';

/** Sixtieths of a degree in one degree, as everywhere else in DrawingML. */
const ANGLE = 60000;

/**
 * The Gaussian standard deviation for a DrawingML blur radius, in the same unit.
 *
 * Three, exactly. Fourteen measurements across `a:outerShdw/@blurRad`,
 * `a:blur/@rad`, `a:glow/@rad` and `a:softEdge/@rad` put the ratio between
 * 0.3300 and 0.3338, and the sweep that produced them had a step of 0.02.
 */
export const BLUR_RADIUS_TO_SIGMA = 1 / 3;

/**
 * How far a glow grows the shape, and a soft edge shrinks it, per unit of `r`.
 *
 * Both blur it by `r` and keep what has any opacity left, or all of it (ECMA-376 20.1.8.3): a Gaussian of
 * a third of `r`, cut off at `r`, has half a shade of 255 left 0.906 of the way (C4; C16, `round`).
 */
export const EDGE_GROWTH_PER_RADIUS = 0.9;

/**
 * A glow uses half the radius it declares.
 *
 * With that halving, a glow's sigma and its outset are the same two constants
 * every other effect uses. Without it a glow appears to have a sigma of r/6 and
 * an outset of 0.47r, which look like two more constants to remember and are
 * not.
 */
export const GLOW_RADIUS_SCALE = 0.5;

export type RectAlignment = 'tl' | 't' | 'tr' | 'l' | 'ctr' | 'r' | 'bl' | 'b' | 'br';

/**
 * The anchor a shadow's scale and skew are applied about, when `@algn` is absent.
 *
 * Bottom centre - which is what the schema says, and, unusually for this
 * sub-phase, what Office does. A shadow doubled with `sx="200000" sy="200000"`
 * and no `@algn` grew 50% to each side horizontally and entirely upward
 * vertically, leaving its bottom edge where it was.
 */
export const DEFAULT_SHADOW_ALIGN: RectAlignment = 'b';

export interface ShadowGeometry {
  /** EMU. */
  readonly blurRad: number;
  /** EMU. */
  readonly dist: number;
  /** Sixtieths of a degree. Zero points along +x and the angle turns toward +y. */
  readonly dir: number;
  /** Thousandths of a percent, as written. 100000 is unity. */
  readonly sx: number;
  readonly sy: number;
  /** Sixtieths of a degree. */
  readonly kx: number;
  readonly ky: number;
  readonly algn: RectAlignment;
  readonly rotWithShape: boolean;
}

export interface OuterShadow extends ShadowGeometry {
  readonly kind: 'outerShdw';
  readonly color: Color;
}

export interface InnerShadow extends ShadowGeometry {
  readonly kind: 'innerShdw';
  readonly color: Color;
}

/**
 * `a:prstShdw`.
 *
 * Twenty presets that nothing documents, that no open renderer implements, and
 * that PowerPoint writes today: twenty of its forty-three legacy shadow styles
 * save as this element rather than as `a:outerShdw`. What each of the twenty
 * paints is recorded in `corpus/ground-truth/lines.json` under `presetShadows`.
 * They are not all plain offset shadows - several squash, stretch or skew.
 */
export interface PresetShadow {
  readonly kind: 'prstShdw';
  readonly prst: string;
  readonly dist: number;
  readonly dir: number;
  readonly color: Color;
}

export interface Glow {
  readonly kind: 'glow';
  /** EMU. */
  readonly rad: number;
  readonly color: Color;
}

export interface SoftEdge {
  readonly kind: 'softEdge';
  /** EMU. */
  readonly rad: number;
}

export interface Blur {
  readonly kind: 'blur';
  /** EMU. */
  readonly rad: number;
  readonly grow: boolean;
}

/**
 * `a:reflection`. Thirteen attributes, all of which PowerPoint's own nine
 * presets name explicitly, so none of them has to be guessed at. Not modelled
 * further here: 2.8 records what a reflection is and 2.10 decides how to paint
 * one.
 */
export interface Reflection {
  readonly kind: 'reflection';
  readonly blurRad: number;
  readonly stA: number;
  readonly stPos: number;
  readonly endA: number;
  readonly endPos: number;
  readonly dist: number;
  readonly dir: number;
  readonly fadeDir: number;
  readonly sx: number;
  readonly sy: number;
  readonly kx: number;
  readonly ky: number;
  readonly algn: RectAlignment;
  readonly rotWithShape: boolean;
}

export type Effect = OuterShadow | InnerShadow | PresetShadow | Glow | SoftEdge | Blur | Reflection;

/** The standard deviation for any DrawingML blur radius. Same unit in and out. */
export function blurSigma(radius: number): number {
  if (radius < 0) {
    throw new PaintError(
      'EFFECT_NEGATIVE_RADIUS',
      `a blur radius of ${String(radius)} EMU is negative`,
      String(radius),
    );
  }
  return radius * BLUR_RADIUS_TO_SIGMA;
}

/** How far a glow grows the shape and how much it blurs it, both in EMU. */
export function glowGeometry(rad: number): { grow: number; sigma: number } {
  const r = rad * GLOW_RADIUS_SCALE;
  return { grow: r * EDGE_GROWTH_PER_RADIUS, sigma: blurSigma(r) };
}

/** How far a soft edge pulls the shape in and how much it blurs it, in EMU. */
export function softEdgeGeometry(rad: number): { shrink: number; sigma: number } {
  return { shrink: rad * EDGE_GROWTH_PER_RADIUS, sigma: blurSigma(rad) };
}

/**
 * The shadow's translation, in EMU.
 *
 * `dir` is zero along +x and turns toward +y, which on a slide is clockwise
 * because y runs down the page. Measured at all eight multiples of 45 degrees
 * and cross-checked against `Shape.Shadow.OffsetX`/`OffsetY`, which agreed to
 * within the half-pixel the bitmap can resolve.
 */
export function shadowOffset(dist: number, dir: number): { dx: number; dy: number } {
  const radians = (dir / ANGLE) * (Math.PI / 180);
  return { dx: dist * Math.cos(radians), dy: dist * Math.sin(radians) };
}

export interface Box {
  readonly x: number;
  readonly y: number;
  readonly w: number;
  readonly h: number;
}

/** The point of a box that `@algn` names. */
export function anchorPoint(algn: RectAlignment, box: Box): { x: number; y: number } {
  const left = algn === 'tl' || algn === 'l' || algn === 'bl';
  const right = algn === 'tr' || algn === 'r' || algn === 'br';
  const top = algn === 'tl' || algn === 't' || algn === 'tr';
  const bottom = algn === 'bl' || algn === 'b' || algn === 'br';
  return {
    x: left ? box.x : right ? box.x + box.w : box.x + box.w / 2,
    y: top ? box.y : bottom ? box.y + box.h : box.y + box.h / 2,
  };
}

/** A 2-D affine transform, in the order SVG's `matrix(a b c d e f)` wants them. */
export type Matrix = readonly [number, number, number, number, number, number];

/**
 * The whole transform a shadow applies to its shape: scale and skew about the
 * anchor `@algn` names, then the `dist`/`dir` translation.
 *
 * Each part was measured on its own against an untransformed control thrown
 * clear of the shape. `sx="200000"` doubled the box's width and left its
 * horizontal centre where it was; `sy="200000"` doubled its height and left its
 * *bottom* where it was; `sy="-100000"` mirrored it about that same bottom edge;
 * `kx="1200000"` widened the box by exactly `h * tan(20 degrees)`. All four are
 * consistent with one anchor, and with `@algn` absent that anchor is bottom
 * centre.
 */
export function shadowMatrix(shadow: ShadowGeometry, box: Box): Matrix {
  const anchor = anchorPoint(shadow.algn, box);
  const sx = shadow.sx / 100000;
  const sy = shadow.sy / 100000;
  const kx = Math.tan((shadow.kx / ANGLE) * (Math.PI / 180));
  const ky = Math.tan((shadow.ky / ANGLE) * (Math.PI / 180));
  const { dx, dy } = shadowOffset(shadow.dist, shadow.dir);

  // Translate the anchor to the origin, skew, scale, translate back, then offset.
  const a = sx;
  const b = ky * sx;
  const c = kx * sy;
  const d = sy;
  const e = anchor.x - (a * anchor.x + c * anchor.y) + dx;
  const f = anchor.y - (b * anchor.x + d * anchor.y) + dy;
  return [a, b, c, d, e, f];
}

/* -------------------------------------------------------------------------- */
/* the filter graph                                                           */
/* -------------------------------------------------------------------------- */

/** What one SVG filter primitive does, before it is named for the ones after it to read. */
type FilterStep =
  | {
      readonly op: 'gaussian';
      readonly in: string;
      readonly stdDeviation: number;
    }
  | {
      readonly op: 'offset';
      readonly in: string;
      readonly dx: number;
      readonly dy: number;
    }
  | {
      readonly op: 'flood';
      readonly color: string;
      readonly opacity: number;
      /** The rectangle that is flooded, or `null` where all of it is. */
      readonly within: Box | null;
    }
  | {
      readonly op: 'composite';
      readonly in: string;
      readonly in2: string;
      readonly operator: 'in' | 'out';
    }
  | { readonly op: 'merge'; readonly inputs: readonly string[] }
  | {
      /** All that `in` covers, however well it can be seen through, with its edge `by` further out, or in. */
      readonly op: 'spread';
      readonly in: string;
      readonly by: number;
      /** The radius of the blur its edge has been given, which it is taken to cover to the end, or 0. */
      readonly faded: number;
    }
  | { readonly op: 'matrix'; readonly in: string; readonly matrix: Matrix };

/**
 * One SVG filter primitive, as data: this package has no DOM, and each renderer builds its nodes its own
 * way. The last of a graph makes the finished picture, and colors are mixed as written, in sRGB (C16,
 * `row`).
 */
export type FilterPrimitive = FilterStep & { readonly result: string };

/** The primitives over a picture, none where it stays as it is. */
export type FilterGraph = readonly FilterPrimitive[];

/** A color as a filter floods with it. */
export interface FloodColor {
  readonly css: string;
  readonly alpha: number;
}

/** A graph as it is built: each step is named for the later ones. */
class GraphBuilder {
  readonly primitives: FilterPrimitive[] = [];

  add(step: FilterStep): string {
    const result = `e${String(this.primitives.length)}`;
    this.primitives.push({ ...step, result });
    return result;
  }

  blurred(source: string, stdDeviation: number): string {
    return this.add({ op: 'gaussian', in: source, stdDeviation });
  }

  flooded({ css, alpha }: FloodColor): string {
    return this.add({ op: 'flood', color: css, opacity: alpha, within: null });
  }

  /** A color as strong as `shape` is opaque. */
  tinted(shape: string, color: FloodColor): string {
    return this.add({ op: 'composite', in: this.flooded(color), in2: shape, operator: 'in' });
  }

  /** A picture where it lies in a rectangle, and nothing around that. */
  cutTo(source: string, within: Box): string {
    const window = this.add({ op: 'flood', color: '#000000', opacity: 1, within });
    return this.add({ op: 'composite', in: source, in2: window, operator: 'in' });
  }
}

/** The rectangle round a box that a matrix moves. */
export function movedBox([a, b, c, d, e, f]: Matrix, { x, y, w, h }: Box): Box {
  const [left, top] = [a * x + c * y + e, b * x + d * y + f];
  const [across, down] = [
    [0, a * w, c * h, a * w + c * h],
    [0, b * w, d * h, b * w + d * h],
  ] as const;
  const [dx, dy] = [Math.min(...across), Math.min(...down)];
  return { x: left + dx, y: top + dy, w: Math.max(...across) - dx, h: Math.max(...down) - dy };
}

/** A rectangle by its edges, which lie at infinity where it has none. */
interface Edges {
  readonly left: number;
  readonly top: number;
  readonly right: number;
  readonly bottom: number;
}

const EVERYWHERE: Edges = { left: -Infinity, top: -Infinity, right: Infinity, bottom: Infinity };

const edgesOf = ({ x, y, w, h }: Box): Edges => ({ left: x, top: y, right: x + w, bottom: y + h });

const boxOf = ({ left, top, right, bottom }: Edges): Box => ({
  x: left,
  y: top,
  w: right - left,
  h: bottom - top,
});

const grownBy = ({ left, top, right, bottom }: Edges, by: number): Edges => ({
  left: left - by,
  top: top - by,
  right: right + by,
  bottom: bottom + by,
});

const shared = (a: Edges, b: Edges): Edges => ({
  left: Math.max(a.left, b.left),
  top: Math.max(a.top, b.top),
  right: Math.min(a.right, b.right),
  bottom: Math.min(a.bottom, b.bottom),
});

const boundsOf = (all: readonly Edges[]): Edges => ({
  left: Math.min(...all.map(({ left }) => left)),
  top: Math.min(...all.map(({ top }) => top)),
  right: Math.max(...all.map(({ right }) => right)),
  bottom: Math.max(...all.map(({ bottom }) => bottom)),
});

/** So many sigmas past an edge a Gaussian has less than half a shade of 255 left. */
const SIGMA_REACH = 3;

/** Where a primitive paints at the most, by where its inputs do. */
function paintedBy(primitive: FilterPrimitive, of: (name: string) => Edges): Edges {
  switch (primitive.op) {
    case 'gaussian':
      return grownBy(of(primitive.in), primitive.stdDeviation * SIGMA_REACH);
    case 'offset': {
      const { left, top, right, bottom } = of(primitive.in);
      const { dx, dy } = primitive;
      return { left: left + dx, top: top + dy, right: right + dx, bottom: bottom + dy };
    }
    case 'matrix':
      return edgesOf(movedBox(primitive.matrix, boxOf(of(primitive.in))));
    case 'flood':
      return primitive.within === null ? EVERYWHERE : edgesOf(primitive.within);
    case 'composite':
      return primitive.operator === 'in'
        ? shared(of(primitive.in), of(primitive.in2))
        : of(primitive.in);
    case 'spread':
      return grownBy(of(primitive.in), primitive.by);
    case 'merge':
      return boundsOf(primitive.inputs.map(of));
  }
}

/**
 * The room a graph needs over a source that paints within `ink`. A filter cuts each of its primitives
 * to its region, so that holds what every one of them paints and not the finished picture alone.
 */
export function filterRegion(primitives: FilterGraph, ink: Box): Box {
  const source = edgesOf(ink);
  const painted = new Map([
    ['SourceAlpha', source],
    ['SourceGraphic', source],
  ]);
  const of = (name: string): Edges => {
    const edges = painted.get(name);
    if (edges !== undefined) return edges;
    throw new PaintError('EFFECT_INPUT', `no filter primitive before it makes "${name}"`, name);
  };
  for (const primitive of primitives) painted.set(primitive.result, paintedBy(primitive, of));
  return boxOf(boundsOf([...painted.values()].filter(({ left }) => left > -Infinity)));
}

/**
 * The graph of the inner shadows, over all the fills of a shape and beneath its lines (C16, `inner`): each
 * is seen where the fills, moved away from `dir`, leave them bare.
 */
export function innerShadowFilter(
  effects: readonly Effect[],
  colorOf: (color: Color) => FloodColor,
): FilterGraph {
  const graph = new GraphBuilder();
  const layers = ['SourceGraphic'];
  for (const effect of effects) {
    if (effect.kind !== 'innerShdw') continue;
    const { dx, dy } = shadowOffset(effect.dist, effect.dir);
    const moved = graph.add({ op: 'offset', in: 'SourceAlpha', dx: -dx, dy: -dy });
    const cast = effect.blurRad > 0 ? graph.blurred(moved, blurSigma(effect.blurRad)) : moved;
    const flood = graph.flooded(colorOf(effect.color));
    const bare = graph.add({ op: 'composite', in: flood, in2: cast, operator: 'out' });
    layers.push(graph.add({ op: 'composite', in: bare, in2: 'SourceAlpha', operator: 'in' }));
  }
  if (layers.length > 1) graph.add({ op: 'merge', inputs: layers });
  return graph.primitives;
}

/**
 * The graph of every other effect, over all a shape paints: `box` is the shape's own, which a shadow is
 * scaled about a point of, and `ink` the rectangle of all it paints, which a blur that does not grow is
 * cut to (C16, `kept`).
 *
 * A file cannot say in which order effects are painted, as `a:effectLst` is a sequence. PowerPoint's is
 * measured, and each is an effect of what those before it made: soft edges, a blur, a glow beneath and
 * shadows beneath that (C4, `stacking`; C16, `turn`, `lit`).
 */
export function effectFilter(
  effects: readonly Effect[],
  box: Box,
  ink: Box,
  colorOf: (color: Color) => FloodColor,
): FilterGraph {
  const graph = new GraphBuilder();
  const [edges, blurs, glows] = [
    effects.filter((effect) => effect.kind === 'softEdge'),
    effects.filter((effect) => effect.kind === 'blur'),
    effects.filter((effect) => effect.kind === 'glow'),
  ];
  // What is painted by then, what tells which pixels it covers, and how far the edge of that is blurred.
  let [shape, cover, faded] = ['SourceGraphic', 'SourceGraphic', 0];
  for (const { rad } of edges) {
    const { shrink, sigma } = softEdgeGeometry(rad);
    const less = graph.add({ op: 'spread', in: cover, by: -shrink, faded: 0 });
    cover = graph.blurred(less, sigma);
    shape = graph.add({ op: 'composite', in: shape, in2: cover, operator: 'in' });
    faded = Math.hypot(faded, rad);
  }
  for (const { rad, grow } of blurs) {
    const blurred = graph.blurred(shape, blurSigma(rad));
    shape = grow ? blurred : graph.cutTo(blurred, ink);
    cover = shape;
    faded = grow ? Math.hypot(faded, rad) : 0;
  }
  for (const { rad, color } of glows) {
    // A glow that reaches nowhere is the shape once more, in its own colors (C16, `nowhere`).
    let glow = shape;
    if (rad > 0) {
      const { grow, sigma } = glowGeometry(rad);
      const more = graph.add({ op: 'spread', in: cover, by: grow, faded });
      glow = graph.tinted(graph.blurred(more, sigma), colorOf(color));
    }
    shape = graph.add({ op: 'merge', inputs: [glow, shape] });
  }

  const shadows = effects.flatMap((effect) => {
    if (effect.kind !== 'outerShdw' && effect.kind !== 'prstShdw') return [];
    if (effect.kind === 'prstShdw') {
      const moved = graph.add({
        op: 'offset',
        in: shape,
        ...shadowOffset(effect.dist, effect.dir),
      });
      return [graph.tinted(moved, colorOf(effect.color))];
    }
    const cast = graph.add({ op: 'matrix', in: shape, matrix: shadowMatrix(effect, box) });
    const soft = effect.blurRad > 0 ? graph.blurred(cast, blurSigma(effect.blurRad)) : cast;
    return [graph.tinted(soft, colorOf(effect.color))];
  });
  if (shadows.length > 0) graph.add({ op: 'merge', inputs: [...shadows, shape] });
  return graph.primitives;
}
