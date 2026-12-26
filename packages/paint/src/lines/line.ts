/**
 * `a:ln` - the stroke.
 *
 * Everything here is a measurement, and four of the numbers contradict either
 * the standard or the obvious reading of it. They are called out where they are
 * defined; the evidence is `corpus/ground-truth/lines.json` and the reasoning is
 * in `docs/adr/phase-2-geometry-and-paint/0023-lines.md`.
 *
 * The shape of the model follows 2.6's `Color` and 2.7's `Fill`: every property
 * that a file may leave unstated is `null`, and the schema default is applied
 * once, in `resolveLine`, rather than at parse time. A renderer needs the
 * resolved value; an editor needs to know whether the file said it.
 */

import { PaintError } from '../errors.js';
import { COMPOUND_RUNS_60, isCompoundName } from './compound-table.js';
import { PRESET_DASHES, type DashSegment } from './dash-table.js';
import type { Fill } from '../fills/fill.js';

/** English Metric Units in one point. A stroke width is always EMU. */
export const EMU_PER_POINT = 12700;

/**
 * The width of an `a:ln` that does not say.
 *
 * 9525 EMU is three quarters of a point, and it is what `Shape.Line.Weight`
 * reports for a stroke with no `@w` - confirmed against a stroke that declares
 * `w="9525"` explicitly and paints identically.
 *
 * Worth knowing what this is *not*. A shape PowerPoint's own UI has not styled
 * carries no `a:ln` element at all; its stroke comes from
 * `p:style/a:lnRef idx="2"` into the theme's `a:lnStyleLst`. So this default
 * governs a hand-written or programmatically-generated `a:ln`, not the ordinary
 * unstyled shape, whose width is a theme question that 2.9 answers.
 */
export const DEFAULT_LINE_WIDTH = 9525;

/**
 * The cap of an `a:ln` that does not say.
 *
 * ECMA-376 gives `ST_LineEndCap` a default of `sq`. Office uses `flat`, and the
 * difference is half a stroke width of ink at each end of every unstyled line in
 * every deck: a 200pt line at 24pt wide measured 300..500 with no `@cap` and
 * with `cap="flat"`, and 288..512 with `cap="sq"`.
 *
 * This is not an edge case hidden behind an unusual attribute. PowerPoint's own
 * authoring UI writes `@cap` for exactly two of its twelve dash styles - the two
 * it calls square dot and round dot - and nothing else. Every other line it has
 * ever written relies on this default.
 */
export const DEFAULT_LINE_CAP: LineCap = 'flat';

/**
 * The join of an `a:ln` with no join element.
 *
 * Round, measured: a stroked corner with no join element and one with `a:round`
 * both reach exactly half a stroke width past the corner, and a bevel reaches
 * 0.33. ECMA-376 states no default. SVG's is `miter`, so a renderer that simply
 * omits `stroke-linejoin` gets a different picture on every sharp corner.
 */
export const DEFAULT_LINE_JOIN: LineJoinKind = 'round';

/**
 * The miter limit of an `a:miter` with no `@lim`, as a multiple of the width.
 *
 * Eight, bracketed to a tenth: corners whose miter ratio was 2, 4, 5, 6, 7 and
 * 7.91 all painted a full miter, and 8.01, 8.11, 12 and 20 all fell back to a
 * bevel. `@lim` itself is a percentage of the whole stroke width and not of half
 * of it - on a corner of ratio 5, `lim="400000"` clips and `lim="600000"` does
 * not.
 *
 * SVG's default `stroke-miterlimit` is 4, so every corner between four and eight
 * widths renders differently unless this is written out explicitly.
 */
export const DEFAULT_MITER_LIMIT = 8;

export type LineCap = 'flat' | 'sq' | 'rnd';
export type LineJoinKind = 'round' | 'bevel' | 'miter';
export type PenAlignment = 'ctr' | 'in';
export type LineEndSize = 'sm' | 'med' | 'lg';

export interface LineJoin {
  readonly kind: LineJoinKind;
  /** A multiple of the stroke width. `null` means the attribute was absent. */
  readonly limit: number | null;
}

/** `a:headEnd` or `a:tailEnd`. */
export interface LineEnd {
  readonly type: string;
  readonly w: LineEndSize;
  readonly len: LineEndSize;
}

export type LineDash =
  | { readonly kind: 'preset'; readonly val: string }
  | { readonly kind: 'custom'; readonly stops: readonly DashSegment[] };

/**
 * `CT_LineProperties`, lazily.
 *
 * `null` everywhere means the file did not say. `w` is EMU.
 */
export interface Line {
  readonly w: number | null;
  readonly cap: LineCap | null;
  readonly cmpd: string | null;
  readonly algn: PenAlignment | null;
  /** `null` is a genuine absence; an explicit `a:noFill` is `{ type: 'none' }`. */
  readonly fill: Fill | null;
  readonly dash: LineDash | null;
  readonly join: LineJoin | null;
  readonly headEnd: LineEnd | null;
  readonly tailEnd: LineEnd | null;
}

export interface ResolvedLine {
  /** EMU. */
  readonly width: number;
  readonly cap: LineCap;
  readonly join: LineJoin & { readonly limit: number };
  readonly algn: PenAlignment;
  readonly cmpd: string;
  readonly fill: Fill;
  /**
   * `null` where nothing is dashed: a solid line, however it says so, and one with no width to dash
   * by.
   */
  readonly dash: readonly DashSegment[] | null;
  readonly headEnd: LineEnd | null;
  readonly tailEnd: LineEnd | null;
}

/** Every property the file left unstated, filled in with what Office does. */
export function resolveLine(line: Line): ResolvedLine {
  const cmpd = line.cmpd ?? 'sng';
  if (!isCompoundName(cmpd)) {
    throw new PaintError('LINE_COMPOUND_UNKNOWN', `a:ln/@cmpd is "${cmpd}"`, cmpd);
  }
  const join = line.join ?? { kind: DEFAULT_LINE_JOIN, limit: null };
  const width = line.w ?? DEFAULT_LINE_WIDTH;
  const dashes = line.dash === null ? [] : dashSegments(line.dash);
  return {
    width,
    cap: line.cap ?? DEFAULT_LINE_CAP,
    join: { kind: join.kind, limit: join.limit ?? DEFAULT_MITER_LIMIT },
    algn: line.algn ?? 'ctr',
    cmpd,
    fill: line.fill ?? { type: 'none' },
    dash: dashes.length === 0 || width === 0 ? null : dashes,
    headEnd: line.headEnd,
    tailEnd: line.tailEnd,
  };
}

/** The on/off pattern for a dash, in multiples of the stroke width. */
export function dashSegments(dash: LineDash): readonly DashSegment[] {
  if (dash.kind === 'custom') return dash.stops;
  const preset = PRESET_DASHES[dash.val];
  if (preset === undefined) {
    throw new PaintError(
      'LINE_DASH_UNKNOWN',
      `a:prstDash/@val is "${dash.val}", which is not one of the eleven`,
      dash.val,
    );
  }
  return preset;
}

/** The least a dash or a gap comes to, in pens (C13, `least`). */
const LEAST = 0.001;

/**
 * The dash pattern in EMU, ready for SVG's `stroke-dasharray`.
 *
 * PowerPoint paints a round cap inside a dash and SVG outside it, so each dash is a width shorter
 * here and its gap as much longer. A square cap leaves dashes flat and lengthens only the line (C13).
 */
export function dashArray(segments: readonly DashSegment[], width: number, cap: LineCap): number[] {
  const inside = cap === 'rnd' ? 1 : 0;
  return segments.flatMap(({ d, sp }) => [
    Math.max(d - inside, LEAST) * width,
    (Math.max(sp, LEAST) + inside) * width,
  ]);
}

/** One rail of a compound stroke, in EMU. */
export interface StrokeRail {
  /** From the path to the rail's middle, and over zero to the right of the way the path runs. */
  readonly offset: number;
  readonly width: number;
}

/**
 * The rails of a compound stroke from left to right, which divide `width` and do not add to it (C4).
 *
 * A centred pen has half its width on either side of its path, and an inset one all of it on the right
 * (C13, `inset`; ADR 0071).
 */
export function compoundRails(cmpd: string, width: number, algn: PenAlignment): StrokeRail[] {
  const runs = COMPOUND_RUNS_60[cmpd];
  if (runs === undefined) {
    throw new PaintError('LINE_COMPOUND_UNKNOWN', `a:ln/@cmpd is "${cmpd}"`, cmpd);
  }
  // Sixtieths, divided last: the rails close on the width exactly.
  const scale = width / 60;
  let at = algn === 'in' ? 0 : -width / 2;
  const rails: StrokeRail[] = [];
  runs.forEach((run, i) => {
    const length = run * scale;
    // Runs alternate rail, gap, rail, ... starting with a rail.
    if (i % 2 === 0) rails.push({ offset: at + length / 2, width: length });
    at += length;
  });
  return rails;
}

/** The smallest device scale a stroke is rounded for: a twentieth of a pixel to the point, 5 % zoom. */
export const MIN_PX_PER_PT = 0.05;

/** A stroke on the export's device grid: its pen, and where the pen sits (F2 and F3). */
export interface DevicePen {
  /** The pen, in EMU: the width in whole device pixels, a half up, never under one. */
  readonly width: number;
  /** Half a device pixel in EMU when the pen is odd, else zero: an odd pen sits on pixel centres. */
  readonly shift: number;
}

/**
 * The pen a stroke is drawn with at `pxPerPt` device pixels to the point: whole ones and never under one
 * (F2, `zoom.json`), an odd pen on pixel centres (F3's SP, `snap.json`).
 *
 * A half pixel rounds up, as it does at 960 wide and not at 1200. `aslant` is for a shape turned by other
 * than quarters, whose pen is as wide as it is written, a pixel at least, and not moved (C13, `turned`).
 */
export function devicePen(widthEmu: number, pxPerPt: number, aslant = false): DevicePen {
  if (!(pxPerPt >= MIN_PX_PER_PT)) {
    throw new PaintError(
      'LINE_DEVICE_SCALE',
      `${String(pxPerPt)} device pixels to the point, under the ${String(MIN_PX_PER_PT)} strokes are rounded for`,
    );
  }
  if (aslant) return { width: Math.max(EMU_PER_POINT / pxPerPt, widthEmu), shift: 0 };
  const px =
    widthEmu <= 0 ? 1 : Math.max(1, Math.floor((widthEmu / EMU_PER_POINT) * pxPerPt + 0.5));
  return {
    width: (px / pxPerPt) * EMU_PER_POINT,
    shift: px % 2 === 1 ? (0.5 / pxPerPt) * EMU_PER_POINT : 0,
  };
}

/** SVG stroke attributes for a single-rail stroke, in EMU. */
export interface SvgStroke {
  readonly 'stroke-width': number;
  readonly 'stroke-linecap': 'butt' | 'square' | 'round';
  readonly 'stroke-linejoin': 'round' | 'bevel' | 'miter';
  readonly 'stroke-miterlimit': number;
  readonly 'stroke-dasharray': readonly number[] | null;
}

const SVG_CAP: Readonly<Record<LineCap, 'butt' | 'square' | 'round'>> = {
  flat: 'butt',
  sq: 'square',
  rnd: 'round',
};

/**
 * The stroke attributes for one rail, each of them written: SVG's defaults are not Office's.
 *
 * A dashed square cap is `butt`: the caller lengthens the line itself (`dashArray`).
 */
export function svgStroke(line: ResolvedLine, railWidth = line.width): SvgStroke {
  const { dash } = line;
  return {
    'stroke-width': railWidth,
    'stroke-linecap': dash !== null && line.cap === 'sq' ? 'butt' : SVG_CAP[line.cap],
    'stroke-linejoin': line.join.kind,
    'stroke-miterlimit': line.join.limit,
    'stroke-dasharray': dash === null ? null : dashArray(dash, railWidth, line.cap),
  };
}
