/**
 * A resolved fill or stroke into SVG.
 *
 * A gradient's vector and a pattern's tile are in the shape's own space, never in fractions of its
 * box: those would shear a ramp across a wide shape and stretch a hatching with it (ADR 0022).
 */

import {
  PATTERN_PIXEL_EMU,
  linearGradientVector,
  pathGeometry,
  resolveColor,
  resolvePattern,
  devicePen,
  svgStops,
  svgStroke,
  toHexColor,
  type ColorContext,
  type Fill,
  type ResolvedLine,
  type Rgba,
} from '@pptx-studio/paint';

import { blipPaint, type MediaResolver } from './image/blip.js';
import { dataUri, imageSize } from './image/header.js';
import { element, num, type AttributeValue, type SvgElement } from './node.js';
import {
  EMU_PER_POINT,
  inverseFrameTransform,
  isAslant,
  type Box,
  type Frame,
  type Vec,
} from './transform.js';

export type Attrs = Record<string, AttributeValue>;

/** Everything that has to live in `<defs>`, with the ids that reach it. */
export class Defs {
  private readonly nodes: SvgElement[] = [];
  private next = 0;
  /** A per-slide prefix, so two slides in one document cannot collide. */
  private readonly prefix: string;
  /** How an image fill reaches its picture; absent means none can be drawn. */
  readonly media: MediaResolver | undefined;
  /** Device pixels to the point the slide is drawn at, or null for a scale nobody has named. */
  readonly pxPerPt: number | null;
  /** One of those pixels in EMU, across and down: a named height may stretch the two apart. */
  readonly pixel: Vec | null;

  // Written out rather than declared as a parameter property: the repository
  // lints for `erasableSyntaxOnly`, so nothing here may need a runtime shim.
  constructor(
    prefix: string,
    media?: MediaResolver,
    pxPerPt: number | null = null,
    pxPerPtDown: number | null = pxPerPt,
  ) {
    this.prefix = prefix;
    this.media = media;
    this.pxPerPt = pxPerPt;
    this.pixel =
      pxPerPt === null || pxPerPtDown === null
        ? null
        : { x: EMU_PER_POINT / pxPerPt, y: EMU_PER_POINT / pxPerPtDown };
  }

  /**
   * What a path or a rectangle says that lies on one picture's pixels. A head says so by being one,
   * and a pen's width is every picture's own (F2).
   */
  get ofDevice(): Attrs {
    return this.pixel === null ? {} : { 'data-device': '' };
  }

  id(): string {
    this.next += 1;
    return `${this.prefix}-${String(this.next)}`;
  }

  add(node: SvgElement): void {
    this.nodes.push(node);
  }

  get length(): number {
    return this.nodes.length;
  }

  toNode(): SvgElement | null {
    return this.nodes.length === 0 ? null : element('defs', {}, this.nodes);
  }
}

/** `toHexColor` writes OOXML's bare `RRGGBB`; CSS and SVG want the hash. */
export function css(color: Rgba): string {
  return `#${toHexColor(color)}`;
}

function colorAttrs(color: Rgba, prefix: 'fill' | 'stroke'): Attrs {
  const attrs: Attrs = { [prefix]: css(color) };
  if (color.a < 1) attrs[`${prefix}-opacity`] = Math.round(color.a * 1000) / 1000;
  return attrs;
}

/* -------------------------------------------------------------------------- */
/* gradients                                                                  */
/* -------------------------------------------------------------------------- */

function stopNodes(fill: Extract<Fill, { type: 'gradient' }>, ctx: ColorContext): SvgElement[] {
  return svgStops(fill, ctx).map((stop) =>
    element('stop', {
      // `svgStops` already returns a fraction. Dividing by a hundred thousand
      // here - as if the offset were still `ST_PositiveFixedPercentage` - put
      // every stop at zero and painted the whole shape in the last stop's
      // colour, which no unit test noticed and the pixel comparison against
      // PowerPoint caught on seventeen samples at once.
      offset: num(stop.offset, 6),
      'stop-color': stop.color,
      ...(stop.opacity < 1 ? { 'stop-opacity': stop.opacity } : {}),
    }),
  );
}

function gradientPaint(
  fill: Extract<Fill, { type: 'gradient' }>,
  ctx: ColorContext,
  box: Box,
  defs: Defs,
): Attrs {
  const id = defs.id();
  const stops = stopNodes(fill, ctx);

  if (fill.shade === null || fill.shade.kind === 'linear') {
    // No `a:lin` and no `a:path` at all: PowerPoint paints the ramp left to
    // right, which is what a zero angle gives.
    const shade = fill.shade ?? { kind: 'linear' as const, ang: 0, scaled: false };
    const vector = linearGradientVector(shade, box.cx, box.cy);
    defs.add(
      element(
        'linearGradient',
        {
          id,
          gradientUnits: 'userSpaceOnUse',
          x1: box.x + vector.x1,
          y1: box.y + vector.y1,
          x2: box.x + vector.x2,
          y2: box.y + vector.y2,
        },
        stops,
      ),
    );
    return { fill: `url(#${id})` };
  }

  const geometry = pathGeometry(fill.shade, box.cx, box.cy);
  const fx = box.x + geometry.fx;
  const fy = box.y + geometry.fy;

  // `path="circle"` maps onto SVG exactly: the outer circle is the shape's own
  // and the focus is `fx`/`fy`, which is the construction ADR 0022 measured.
  // `rect` and `shape` are a Chebyshev distance - concentric rectangles - which
  // SVG has no primitive for; an ellipse inscribed in the shape is the closest
  // single element and is visibly nearer than a circle on anything but a square.
  // Recorded as an open question rather than as a solved one.
  if (geometry.metric === 'radial') {
    defs.add(
      element(
        'radialGradient',
        {
          id,
          gradientUnits: 'userSpaceOnUse',
          cx: box.x + geometry.cx,
          cy: box.y + geometry.cy,
          r: geometry.radius,
          fx,
          fy,
        },
        stops,
      ),
    );
  } else {
    const rx = Math.max(box.cx, 1) / 2;
    const ry = Math.max(box.cy, 1) / 2;
    defs.add(
      element(
        'radialGradient',
        {
          id,
          gradientUnits: 'userSpaceOnUse',
          cx: 0,
          cy: 0,
          r: 1,
          gradientTransform: `translate(${num(fx)} ${num(fy)}) scale(${num(rx)} ${num(ry)})`,
        },
        stops,
      ),
    );
  }
  return { fill: `url(#${id})` };
}

/* -------------------------------------------------------------------------- */
/* patterns                                                                   */
/* -------------------------------------------------------------------------- */

/**
 * A pattern starts at the slide's corner, and turns or mirrors with nothing it fills (C12, ADR
 * 0070).
 */
function patternPaint(
  fill: Extract<Fill, { type: 'pattern' }>,
  ctx: ColorContext,
  frame: Frame,
  defs: Defs,
): Attrs {
  const id = defs.id();
  const tile = resolvePattern(fill, ctx);
  const toSlide = inverseFrameTransform(frame);
  const cells: SvgElement[] = [];
  for (let row = 0; row < tile.rows; row++) {
    for (let col = 0; col < tile.cols; col++) {
      const coverage = tile.coverage[row * tile.cols + col] ?? 0;
      if (coverage <= 0) continue;
      cells.push(
        element('rect', {
          x: col * PATTERN_PIXEL_EMU,
          y: row * PATTERN_PIXEL_EMU,
          width: PATTERN_PIXEL_EMU,
          height: PATTERN_PIXEL_EMU,
          ...colorAttrs({ ...tile.fg, a: tile.fg.a * coverage }, 'fill'),
        }),
      );
    }
  }
  defs.add(
    element(
      'pattern',
      {
        id,
        patternUnits: 'userSpaceOnUse',
        width: tile.width,
        height: tile.height,
        ...(toSlide === '' ? {} : { patternTransform: toSlide }),
      },
      [
        element('rect', {
          x: 0,
          y: 0,
          width: tile.width,
          height: tile.height,
          ...colorAttrs(tile.bg, 'fill'),
        }),
        ...cells,
      ],
    ),
  );
  return { fill: `url(#${id})` };
}

/* -------------------------------------------------------------------------- */
/* fills                                                                      */
/* -------------------------------------------------------------------------- */

/**
 * The `fill` attributes for a path drawn in the space of `frame`.
 *
 * `box` is the rectangle the fill is laid out over, in that same space: a shape's own, or for an
 * `a:grpFill` the enclosing group's content bounds.
 */
export function fillAttributes(
  fill: Fill | null,
  ctx: ColorContext,
  box: Box,
  frame: Frame,
  defs: Defs,
): Attrs {
  if (fill === null) return { fill: 'none' };
  switch (fill.type) {
    case 'solid':
      return colorAttrs(resolveColor(fill.color, ctx), 'fill');
    case 'gradient':
      return gradientPaint(fill, ctx, box, defs);
    case 'pattern':
      return patternPaint(fill, ctx, frame, defs);
    case 'blip':
      return blipPaint(fill, ctx, box, defs, defs.media, imageSize, dataUri);
    case 'group':
      // A `grpFill` that reached no enclosing group paints nothing. Measured on
      // a top-level shape and on a group whose own fill is `a:noFill`.
      return { fill: 'none' };
    case 'none':
    default:
      return { fill: 'none' };
  }
}

/* -------------------------------------------------------------------------- */
/* strokes                                                                    */
/* -------------------------------------------------------------------------- */

/**
 * What a stroke is painted with: a colour, or the paint server a fill of the same kind would use.
 */
export function inkAttributes(
  fill: Fill,
  ctx: ColorContext,
  box: Box,
  frame: Frame,
  defs: Defs,
): Attrs {
  if (fill.type === 'solid') return colorAttrs(resolveColor(fill.color, ctx), 'stroke');
  return { stroke: fillAttributes(fill, ctx, box, frame, defs)['fill'] ?? 'none' };
}

/** A pen's ink, on what is filled with it: a head, or a line drawn as its outline. */
export const asFill = ({ stroke, 'stroke-opacity': opacity }: Readonly<Attrs>): Attrs => ({
  fill: stroke,
  'fill-opacity': opacity,
  stroke: 'none',
});

/** A pen on the outline of all it draws: filled with its ink, and with no width of its own. */
export const asSwept = (pen: Readonly<Attrs>): Attrs => ({
  fill: pen['stroke'],
  'fill-opacity': pen['stroke-opacity'],
  ...pen,
  'stroke-width': 0,
});

/**
 * What one pen draws, as the one figure it is: what is under it shows through all of it alike (C13,
 * `clear`). A gradient or a pattern that is clear in places is each node's own.
 */
export function asOne(
  pen: Readonly<Attrs>,
  draw: (pen: Readonly<Attrs>) => readonly SvgElement[],
): readonly SvgElement[] {
  const { 'stroke-opacity': opacity, ...opaque } = pen;
  const nodes = draw(pen);
  if (opacity === undefined || nodes.length < 2) return nodes;
  return [element('g', { opacity }, draw(opaque))];
}

/** Which side of a line its pen is on: `in` is an inset pen, whose band is filled (C13, `inset`). */
export type StrokeBand = 'centre' | 'in';

export interface StrokePaint {
  readonly attrs: Attrs;
  readonly band: StrokeBand;
  readonly line: ResolvedLine;
  /** The pen it is stroked with, in EMU: twice the line's for a one-sided band. */
  readonly width: number;
  /** Half a device pixel in EMU for an odd pen at a named scale, else zero (F3, `snap.json`). */
  readonly shift: number;
  /** Whether the true width is a whole number of device pixels at the named scale, so the pen is the width. */
  readonly whole: boolean;
}

/** How far the device pen may sit from the true width and still be it: the width's own rounding. */
const PEN_IS_WIDTH_WITHIN_EMU = 1;

/**
 * The `stroke` attributes for one shape, or `null` when nothing is stroked.
 *
 * A compound line is one rail as wide as all of them (ADR 0071, open question 2).
 */
export function strokeAttributes(
  line: ResolvedLine | null,
  ctx: ColorContext,
  box: Box,
  frame: Frame,
  defs: Defs,
  forced?: StrokeBand,
): StrokePaint | null {
  if (line === null || line.fill.type === 'none' || line.width < 0) return null;

  // At a named device scale the export's whole-pixel widths; otherwise the true width, and a
  // hairline as one screen pixel on the line, which no transform scales (F2, `zoom.json`).
  const hairline = line.width === 0 && defs.pxPerPt === null;
  const band: StrokeBand = forced ?? (line.algn === 'in' && !hairline ? 'in' : 'centre');
  const pen = defs.pxPerPt === null ? null : devicePen(line.width, defs.pxPerPt, isAslant(frame));
  // A one-sided band is the half of a pen twice as wide.
  const width = (pen === null ? line.width : pen.width) * (band === 'centre' ? 1 : 2);
  const svg = svgStroke(line, width);
  const attrs: Attrs = {
    'stroke-linecap': svg['stroke-linecap'],
    'stroke-linejoin': svg['stroke-linejoin'],
    'stroke-miterlimit': svg['stroke-miterlimit'],
  };
  if (hairline) {
    attrs['stroke-width'] = band === 'centre' ? 1 : 2;
    attrs['vector-effect'] = 'non-scaling-stroke';
  } else {
    attrs['stroke-width'] = width;
  }
  if (svg['stroke-dasharray'] !== null) {
    attrs['stroke-dasharray'] = svg['stroke-dasharray'].map((value) => num(value)).join(' ');
  }

  Object.assign(attrs, inkAttributes(line.fill, ctx, box, frame, defs));

  return {
    attrs,
    band,
    line,
    width,
    shift: pen === null ? 0 : pen.shift,
    whole: pen !== null && Math.abs(pen.width - line.width) <= PEN_IS_WIDTH_WITHIN_EMU,
  };
}
