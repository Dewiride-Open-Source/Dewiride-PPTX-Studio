/**
 * One placed shape, as SVG nodes.
 *
 * ## One `<path>` per `a:path`, and that is not a stylistic choice
 *
 * The 187 presets hold 320 paths and 60 of them have paths that disagree about
 * fill or stroke - `smileyFace` draws a filled head and an unfilled mouth, and
 * every one of the 17 action buttons draws a filled plate with an unfilled glyph
 * on it. Merging a shape's paths into one `d` cannot render any of those, which
 * is why `@pptx-studio/geometry` hands over a list and this keeps it a list.
 *
 * ## Text is a sibling, and that is not a stylistic choice either
 *
 * A `flipH` mirrors the outline and leaves the glyphs alone - measured 20 of 20
 * in T8 - so the text cannot sit inside the group that carries the mirror. It
 * gets its own group with its own turn, emitted beside this one.
 *
 * ## The transform, and why the mirror is innermost
 *
 * SVG applies a transform list right to left, so
 * `translate(centre) rotate(a) scale(±1) translate(-half)` moves the local box
 * to the origin, mirrors it, rotates it and puts it on the slide - which is the
 * order C6 measured: PowerPoint asked to mirror a shape already at 30 degrees
 * writes minus thirty with a flip, and only a renderer that flips first has to.
 */

import {
  pathData,
  type PathSegment,
  type Point,
  type ResolvedGeometry,
  type ResolvedPath,
} from '@pptx-studio/geometry';
import { headPens, lineHead, resolveLine } from '@pptx-studio/paint';

import { isShadedWithin, withEffects, withInnerShadows } from './effects/filter.js';
import {
  asFill,
  asOne,
  asSwept,
  type Defs,
  fillAttributes,
  strokeAttributes,
  type Attrs,
  type StrokePaint,
} from './paint.js';
import { element, num, type SvgElement, type SvgNode } from './node.js';
import { geometryIn, type Placed } from './layout.js';
import { drawnLine, NO_ENDS, type DrawnLine, type Ends, type Stroke } from './line-ends/fit.js';
import { headNode } from './line-ends/head.js';
import { frameOnPixels, inPixelsOn, movedOver } from './line-ends/pixels.js';
import type { InPixels } from './line-ends/round.js';
import { borderAlong } from './picture/border.js';
import { tableNodes } from './table/draw.js';
import { shapeTextNodes, type TextEngine } from './text/draw.js';
import {
  frameTransform,
  isAslant,
  swapsExtents,
  type Box,
  type Frame,
  type Vec,
} from './transform.js';

/** Identifying attributes, so a caller can hit-test and a human can read a diff. */
function identity(placed: Placed): Attrs {
  return {
    'data-shape': String(placed.shape.cNvPrId),
    'data-name': placed.shape.name === '' ? null : placed.shape.name,
    ...(placed.shape.descr === null ? {} : { 'aria-label': placed.shape.descr }),
  };
}

/** The fill's rectangle, moved into the shape's own coordinate space. */
function localFillBox(placed: Placed): Box {
  return {
    x: placed.fillBox.x - placed.frame.x,
    y: placed.fillBox.y - placed.frame.y,
    cx: placed.fillBox.cx,
    cy: placed.fillBox.cy,
  };
}

function drawablePaths(placed: Placed): readonly ResolvedPath[] {
  // A path whose evaluation reached a non-finite number emits an empty `d`, and
  // a `d` holding a NaN is not merely wrong - a browser drops the whole element
  // and says nothing. `geometry` already refuses to emit one; this drops it.
  return placed.geometry?.paths.filter((path) => path.finite && path.d !== '') ?? [];
}

/**
 * The heads each path's runs are drawn with (C13): of the paths with nothing closed in them, a
 * line's head is on the first and its tail on the last.
 */
function endsOf(
  paths: readonly ResolvedPath[],
  { line, band, width }: StrokePaint,
  pxPerPt: number | null,
): (path: ResolvedPath) => Ends {
  const pens = headPens(band === 'centre' ? line.width : 2 * line.width, width, pxPerPt);
  const [head, tail] = [lineHead(line.headEnd, pens, width), lineHead(line.tailEnd, pens, width)];
  const open = paths.filter((path) => path.stroke && isOpen(path));
  return (path) => ({
    head: path === open[0] ? head : null,
    tail: path === open.at(-1) ? tail : null,
  });
}

/** How far apart two coordinates may be and still share a pixel row: one EMU. */
const ALIGNED_EMU = 1;

const aligned = (a: Point, b: Point): boolean =>
  Math.abs(a.x - b.x) <= ALIGNED_EMU || Math.abs(a.y - b.y) <= ALIGNED_EMU;

/** Whether every edge of every path is horizontal or vertical on the slide: what the export snaps (F3, `snap.json`). */
function rectilinear(paths: readonly ResolvedPath[], frame: Frame): boolean {
  if (isAslant(frame)) return false;
  for (const path of paths) {
    let start: Point | null = null;
    let at: Point | null = null;
    for (const segment of path.segments) {
      switch (segment.kind) {
        case 'move':
          start = segment.to;
          at = segment.to;
          break;
        case 'line':
          if (at === null || !aligned(at, segment.to)) return false;
          at = segment.to;
          break;
        case 'close':
          if (at !== null && start !== null && !aligned(at, start)) return false;
          at = start;
          break;
        default:
          return false;
      }
    }
  }
  return true;
}

/** Half a device pixel down and right on the slide, as the shape's own coordinates see it. */
function penShift(frame: Frame, shift: number): string {
  const turns = (Math.round(frame.rot / 90) % 4) as 0 | 1 | 2 | 3;
  const [x, y] = [
    [shift, shift],
    [shift, -shift],
    [-shift, -shift],
    [-shift, shift],
  ][turns] as [number, number];
  return `translate(${num(frame.flipH ? -x : x)} ${num(frame.flipV ? -y : y)})`;
}

interface Grid {
  readonly snapped: boolean;
  readonly crisp: Attrs;
  readonly shifted: Attrs;
  readonly placed: OnPixels;
  /** How much larger each way an inset pen draws an outline without a hollow. */
  readonly grows: Vec;
  /** A pixel, where the pen draws what one sweeps on its corner along an open line. */
  readonly thin: Vec | null;
  readonly inPixels: InPixels;
  /** What marks a node as drawn for this scale alone. */
  readonly ofDevice: Attrs;
}

/**
 * A shape's path as it is drawn in a box on whole pixels, or `null` where they are not named or its
 * shape lies where it is turned to.
 */
type OnPixels = (path: ResolvedPath) => readonly PathSegment[] | null;

/**
 * The paths of a shape in its box on whole pixels and `shift` past it (C13, `grid`), worked out when
 * one is first asked for.
 */
function pathsOnPixels(placed: Placed, pixel: Vec | null, shift: number): OnPixels {
  const { shape, frame, geometry, geometrySource } = placed;
  const onto = pixel === null ? null : frameOnPixels(frame, pixel);
  if (onto === null || geometry === null || geometrySource === null) return () => null;
  let drawn: ResolvedGeometry | null = null;
  return (path) => {
    drawn ??= geometryIn(geometrySource, onto, shape.name);
    const same = drawn.paths[geometry.paths.indexOf(path)];
    // In a box that comes to no pixels some presets divide by nothing.
    if (same?.finite !== true) return movedOver(path.segments, frame, frame, shift);
    return movedOver(same.segments, onto, frame, shift);
  };
}

/**
 * Whether a pen is one pixel, of one colour and centred, in a shape turned by halves if at all (C13,
 * `thin`).
 */
const isThin = ({ band, line, width, shift }: StrokePaint, frame: Frame): boolean =>
  band === 'centre' && line.fill.type === 'solid' && width <= 2 * shift && !swapsExtents(frame.rot);

const NOWHERE: Vec = { x: 0, y: 0 };

/**
 * How much larger along its own axes an inset pen draws a shape's outline: a pixel, or the pen
 * where that is less (C13, `grown`).
 */
function growthUnder(width: number, frame: Frame, pixel: Vec | null): Vec {
  if (pixel === null) return NOWHERE;
  const { x, y } = swapsExtents(frame.rot) ? { x: pixel.y, y: pixel.x } : pixel;
  return { x: Math.min(x, width), y: Math.min(y, width) };
}

const isOpen = ({ segments }: ResolvedPath): boolean =>
  segments.every(({ kind }) => kind !== 'close');

const strokeNode = ({ d, phase }: Stroke, attrs: Attrs): SvgElement =>
  element('path', {
    d,
    fill: 'none',
    ...attrs,
    ...(phase === null ? { 'stroke-dasharray': null } : {}),
    ...(phase === null || phase === 0 ? {} : { 'stroke-dashoffset': phase }),
  });

const isCurved = ({ segments }: ResolvedPath): boolean =>
  segments.some(({ kind }) => kind === 'quad' || kind === 'cubic' || kind === 'arc');

/**
 * A picture's border along the outline of all within half its pen of the path (C15), crisp
 * where the pen is as wide as it is written (F3, `BT`).
 */
function borderNodes(path: ResolvedPath, stroke: StrokePaint, grid: Grid): readonly SvgElement[] {
  const { line, width, attrs } = stroke;
  const { inPixels } = grid;
  const around = borderAlong(path.segments, line.width / 2, inPixels);
  const pen = { line, width, inset: false, grows: NOWHERE, thin: null, inPixels };
  const whole = [{ d: pathData(around), phase: null }];
  const { strokes } = drawnLine(around, pen, NO_ENDS) ?? { strokes: whole };
  return strokes.map((one) =>
    strokeNode(one, {
      ...(isCurved(path) ? grid.ofDevice : {}),
      ...attrs,
      'data-band': 'out',
      ...(grid.snapped && stroke.whole ? { 'shape-rendering': 'crispEdges' } : {}),
    }),
  );
}

/**
 * A path's fill, its pen and its heads: the first two in one node where the pen is drawn on the path
 * itself. An open line, an inset pen and round dashes are in the shape's box on whole pixels and
 * antialiased (C13).
 */
function strokedNodes(
  path: ResolvedPath,
  fillAttrs: Attrs,
  stroke: StrokePaint,
  grid: Grid,
  ends: Ends,
): SvgElement[] {
  const { line } = stroke;
  const inset = stroke.band === 'in';
  const open = isOpen(path);
  const soft = open || inset || (line.cap === 'rnd' && line.dash !== null);
  const placed = soft ? grid.placed(path) : null;
  const { grows, thin, inPixels } = grid;
  const pen = { line, width: stroke.width, inset, grows, thin: open ? thin : null, inPixels };
  const drawn = drawnLine(placed ?? path.segments, pen, ends);
  const whole = { d: placed === null ? path.d : pathData(placed), phase: null };
  const asWritten: DrawnLine = { strokes: [whole], band: '', swept: '', heads: [], byPen: false };
  const { heads, band, swept, strokes, byPen } = drawn ?? asWritten;
  const onGrid = placed === null ? { ...grid.crisp, ...grid.shifted } : {};
  const penOf = (ink: Attrs): Attrs => ({
    ...(placed !== null || byPen ? grid.ofDevice : {}),
    ...ink,
    ...(drawn !== null && swept === '' && line.cap === 'sq' ? { 'stroke-linecap': 'butt' } : {}),
    ...onGrid,
  });
  // A fill stays where it lies and its pen is moved: two paths at every zoom, or a gate sees one
  // go.
  const moved = grid.snapped || placed !== null;
  const filled = fillAttrs['fill'] !== 'none';
  const apart = inset || (moved && filled);
  if (!apart && heads.length === 0 && strokes.length === 1 && strokes[0]?.d === path.d) {
    return [element('path', { d: path.d, ...fillAttrs, ...penOf(stroke.attrs) })];
  }
  return [
    ...(filled
      ? [element('path', { d: path.d, ...fillAttrs, stroke: 'none', ...grid.crisp })]
      : []),
    ...asOne(stroke.attrs, (ink) => [
      ...(band === '' ? [] : [element('path', { d: band, ...grid.ofDevice, ...asFill(ink) })]),
      ...(swept === '' ? [] : [element('path', { d: swept, ...asSwept(penOf(ink)) })]),
      ...strokes.map((one) => strokeNode(one, penOf(ink))),
      ...heads.map((head) => headNode(head, ink)),
    ]),
  ];
}

const UNFILLED: Attrs = { fill: 'none' };

/** The nodes of a path's line, and of its fill where one node paints both. */
type LineOf = (path: ResolvedPath, fill: Attrs) => readonly SvgElement[];

/**
 * A shape's fills, and its lines to go over all of them (C16, `order`): the path that is filled last and
 * lined first is one node where `isOneNode`.
 */
function fillsAndLines(
  paths: readonly ResolvedPath[],
  fill: Attrs,
  crisp: Attrs,
  lineOf: LineOf | null,
  isOneNode: (path: ResolvedPath) => boolean,
): { readonly fills: readonly SvgElement[]; readonly lines: readonly SvgElement[] } {
  // `a:path/@fill="none"` is the path saying it is an outline, not the shape
  // saying it has no fill - `smileyFace`'s mouth against its face.
  const isFilled = (path: ResolvedPath): boolean => path.fill !== 'none' && fill['fill'] !== 'none';
  const isLined = (path: ResolvedPath): boolean => path.stroke && lineOf !== null;
  const last = paths.findLast(isFilled);
  const both = last !== undefined && last === paths.find(isLined) && isOneNode(last) ? last : null;
  return {
    // A path that paints nothing is there all the same, to be clicked on.
    fills: paths
      .filter((path) => path !== both && (isFilled(path) || !isLined(path)))
      .map((path) => {
        const own = isFilled(path) ? fill : UNFILLED;
        return element('path', { d: path.d, ...own, stroke: 'none', ...crisp });
      }),
    lines: paths
      .filter(isLined)
      .flatMap((path) => lineOf?.(path, path === both ? fill : UNFILLED) ?? []),
  };
}

/**
 * The nodes for one shape, in painting order.
 *
 * A group contributes only its children: measured in C6, **a group's own fill
 * is never painted** - it exists to be asked for by a child's `a:grpFill` - so
 * a group emits a `<g>` for structure and nothing that puts ink down.
 */
export function shapeNodes(
  placed: Placed,
  defs: Defs,
  text: TextEngine | null = null,
): readonly SvgNode[] {
  if (placed.shape.kind === 'grpSp') {
    return [
      element(
        'g',
        identity(placed),
        placed.children.flatMap((child) => shapeNodes(child, defs, text)),
      ),
    ];
  }

  // The shape's own group carries the mirror a `flipH` asks for and text is
  // never mirrored, so the text group is a sibling and not a child.
  const glyphs = text === null ? [] : shapeTextNodes(placed, text);
  if (placed.table !== null) {
    const transform = frameTransform(placed.frame);
    const attrs = { ...identity(placed), ...(transform === '' ? {} : { transform }) };
    return [element('g', attrs, tableNodes(placed, placed.table, defs)), ...glyphs];
  }
  const paths = drawablePaths(placed);
  if (paths.length === 0) return glyphs;

  const box: Box = { x: 0, y: 0, cx: placed.frame.cx, cy: placed.frame.cy };
  const fillBox = localFillBox(placed);
  const fill = fillAttributes(placed.fill, placed.colorContext, fillBox, placed.frame, defs);
  const isPicture = placed.shape.kind === 'pic';
  const stroke = strokeAttributes(
    placed.appearance.line === null ? null : resolveLine(placed.appearance.line),
    placed.colorContext,
    fillBox,
    placed.frame,
    defs,
    isPicture ? 'centre' : undefined,
  );

  // At a named scale a level or an upright edge is on the device grid and an odd pen on pixel
  // centres; a curve, or a closed outline with a slanted edge, is where it lies (ADR 0054).
  const snapped = defs.pxPerPt !== null && rectilinear(paths, placed.frame);
  const crisp: Attrs = snapped ? { 'shape-rendering': 'crispEdges' } : {};
  const shifted: Attrs =
    snapped && stroke !== null && stroke.shift > 0
      ? { transform: penShift(placed.frame, stroke.shift) }
      : {};

  const { pixel, ofDevice } = defs;
  const grid: Grid = {
    snapped,
    crisp,
    shifted,
    placed: pathsOnPixels(placed, pixel, stroke?.shift ?? 0),
    grows: stroke === null ? NOWHERE : growthUnder(stroke.line.width, placed.frame, pixel),
    thin: stroke !== null && isThin(stroke, placed.frame) ? pixel : null,
    inPixels: inPixelsOn(placed.frame, pixel),
    ofDevice,
  };

  const effects = placed.appearance.effects ?? [];
  // A path that says it is flat is lined as any other shape's.
  const isBordered = (path: ResolvedPath): boolean => isPicture && path.extrusionOk;
  let lineOf: LineOf | null = null;
  if (stroke !== null) {
    const ends = endsOf(paths, stroke, defs.pxPerPt);
    lineOf = (path, fillAttrs) =>
      isBordered(path)
        ? borderNodes(path, stroke, grid)
        : strokedNodes(path, fillAttrs, stroke, grid, ends(path));
  }
  const isOneNode = (path: ResolvedPath): boolean => !isBordered(path) && !isShadedWithin(effects);
  const { fills, lines } = fillsAndLines(paths, fill, crisp, lineOf, isOneNode);

  const transform = frameTransform(placed.frame);
  const ctx = placed.colorContext;
  const body = withEffects(
    [...withInnerShadows(fills, effects, ctx, defs), ...lines],
    effects,
    ctx,
    box,
    defs,
  );

  return [
    element('g', { ...identity(placed), ...(transform === '' ? {} : { transform }) }, body),
    ...glyphs,
  ];
}
