/** A shape's effects as SVG filters: one over its fills, and one over all it paints (ADR 0023; C16). */

import {
  BLUR_RADIUS_TO_SIGMA,
  EDGE_GROWTH_PER_RADIUS,
  effectFilter,
  filterRegion,
  innerShadowFilter,
  resolveColor,
  type Box as Rect,
  type Color,
  type ColorContext,
  type Effect,
  type FilterGraph,
  type FilterPrimitive,
  type FloodColor,
} from '@pptx-studio/paint';

import { element, num, type SvgElement } from '../node.js';
import { css, type Attrs, type Defs } from '../paint.js';
import { EMU_PER_POINT, type Box } from '../transform.js';

import { inkOf } from './ink.js';

/**
 * A filter is written in points, not EMU: Chromium rasterises a rotated filter at the
 * resolution of its user space, and 12700 units to the point is seconds a shape (ADR 0054).
 */
const FILTER_UNIT = EMU_PER_POINT;
const INTO_FILTER_SPACE = `scale(${num(FILTER_UNIT)})`;
const OUT_OF_FILTER_SPACE = `scale(${String(1 / FILTER_UNIT)})`;

const pt = (emu: number): number => emu / FILTER_UNIT;
/** What an edge on a pixel's own edge can leave in the next pixel, in shades of 255: nothing is painted there. */
const TRACE = 1;
/**
 * The share of its strength a blur is cut at to move an edge, and how many deviations out that is: 1.56 by
 * the three boxes Chromium blurs with on a processor, and 1.63 by the Gaussian of a graphics card.
 */
const [CUT_AT, CUT_REACH] = [0.05, 1.6];
/** The share of a move that a square makes first, so that the blur leaves enough of the thinnest line. */
const SQUARE_SHARE = 0.2;
/** How far a blur is still seen past where it is cut, per unit of its radius. */
const PAST_CUT = EDGE_GROWTH_PER_RADIUS - CUT_REACH * BLUR_RADIUS_TO_SIGMA;
const region = ({ x, y, w, h }: Rect): Attrs => ({
  x: pt(x),
  y: pt(y),
  width: pt(w),
  height: pt(h),
});

type Drawn = Exclude<FilterPrimitive, { readonly op: 'matrix' }>;
type Spread = Extract<FilterPrimitive, { readonly op: 'spread' }>;

/**
 * SVG filters have no affine primitive, so an outer shadow is drawn as far off as its transform puts it
 * and as large and upright as its shape: exact for one that is neither scaled nor skewed.
 */
function drawable(primitive: FilterPrimitive): Drawn {
  if (primitive.op !== 'matrix') return primitive;
  const { in: source, result, matrix } = primitive;
  return { op: 'offset', in: source, result, dx: matrix[4], dy: matrix[5] };
}

/** Every pixel that is more than so many shades of 255 opaque as a whole one, and any other as none. */
const coverNode = (source: string, result: string, above: number): SvgElement => {
  const values = `0 0 0 0 0 0 0 0 0 0 0 0 0 0 0 0 0 0 255 ${num(-above)}`;
  return element('feColorMatrix', { in: source, result, type: 'matrix', values });
};

/**
 * What covers a shape with its edge moved as far in every direction, by a blur that is cut: PowerPoint cuts its
 * own where it ends, and no two browsers' blurs end alike (ECMA-376 20.1.8.3; C16, `round`).
 */
function spreadNodes({ in: source, result, by, faded }: Spread): readonly SvgElement[] {
  const [cover, square, soft] = [`${result}a`, `${result}b`, `${result}c`];
  const far = pt(Math.abs(by) + faded * PAST_CUT);
  const radius = far * SQUARE_SHARE;
  const [operator, cut] = by > 0 ? ['dilate', CUT_AT] : ['erode', 1 - CUT_AT];
  const stdDeviation = (far - radius) / CUT_REACH;
  return [
    coverNode(source, cover, faded > 0 ? 255 * CUT_AT : TRACE),
    element('feMorphology', { in: cover, result: square, operator, radius }),
    element('feGaussianBlur', { in: square, result: soft, stdDeviation }),
    coverNode(soft, result, 255 * cut),
  ];
}

function primitiveNode(primitive: Exclude<Drawn, Spread>): SvgElement {
  const { op, result } = primitive;
  switch (op) {
    case 'gaussian': {
      const stdDeviation = pt(primitive.stdDeviation);
      return element('feGaussianBlur', { in: primitive.in, result, stdDeviation });
    }
    case 'offset': {
      const [dx, dy] = [pt(primitive.dx), pt(primitive.dy)];
      return element('feOffset', { in: primitive.in, result, dx, dy });
    }
    case 'flood': {
      const { color, opacity, within } = primitive;
      const flood = { result, 'flood-color': color, 'flood-opacity': opacity };
      return element('feFlood', { ...flood, ...(within === null ? {} : region(within)) });
    }
    case 'composite': {
      const { in: source, in2, operator } = primitive;
      return element('feComposite', { in: source, in2, result, operator });
    }
    case 'merge': {
      const inputs = primitive.inputs.map((input) => element('feMergeNode', { in: input }));
      return element('feMerge', { result }, inputs);
    }
  }
}

const nodesOf = (primitive: Drawn): readonly SvgElement[] =>
  primitive.op === 'spread' ? spreadNodes(primitive) : [primitiveNode(primitive)];

/** Nodes under a graph over all they paint, or as they were where it has nothing in it. */
function underGraph(
  nodes: readonly SvgElement[],
  graphOver: (ink: Rect) => FilterGraph,
  defs: Defs,
): readonly SvgElement[] {
  const ink = inkOf(nodes);
  const primitives = ink === null ? [] : graphOver(ink).map(drawable);
  if (ink === null || primitives.length === 0) return nodes;
  const id = defs.id();
  const attrs = {
    id,
    filterUnits: 'userSpaceOnUse',
    'color-interpolation-filters': 'sRGB',
    ...region(filterRegion(primitives, ink)),
  };
  defs.add(element('filter', attrs, primitives.flatMap(nodesOf)));
  return [
    element('g', { transform: INTO_FILTER_SPACE, filter: `url(#${id})` }, [
      element('g', { transform: OUT_OF_FILTER_SPACE }, nodes),
    ]),
  ];
}

const colorIn =
  (ctx: ColorContext) =>
  (color: Color): FloodColor => {
    const rgba = resolveColor(color, ctx);
    return { css: css(rgba), alpha: rgba.a };
  };

/** Whether an inner shadow lies between a shape's fills and its lines. */
export const isShadedWithin = (effects: readonly Effect[]): boolean =>
  effects.some(({ kind }) => kind === 'innerShdw');

/** All the fills of a shape under its inner shadows, which its lines are painted over (C16, `inner`). */
export function withInnerShadows(
  fills: readonly SvgElement[],
  effects: readonly Effect[],
  ctx: ColorContext,
  defs: Defs,
): readonly SvgElement[] {
  if (!isShadedWithin(effects)) return fills;
  return underGraph(fills, () => innerShadowFilter(effects, colorIn(ctx)), defs);
}

/** All a shape paints under its other effects. */
export function withEffects(
  nodes: readonly SvgElement[],
  effects: readonly Effect[],
  ctx: ColorContext,
  { x, y, cx, cy }: Box,
  defs: Defs,
): readonly SvgElement[] {
  if (effects.length === 0) return nodes;
  const box = { x, y, w: cx, h: cy };
  return underGraph(nodes, (ink) => effectFilter(effects, box, ink, colorIn(ctx)), defs);
}
