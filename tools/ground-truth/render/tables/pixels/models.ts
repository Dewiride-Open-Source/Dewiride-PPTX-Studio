/**
 * The readings C12's probes are scored against: each rule, its rivals, and the picture either draws.
 *
 * Which figures a table's borders are is C11's question, so its winners answer it. Lengths here are
 * pixels of the export unless they are said to be points.
 */

import { compoundRails, PATTERN_TILES } from '../../../../../packages/paint/dist/index.js';
import {
  blankPicture,
  EXPORT_SAMPLING,
  halfTurn,
  kept,
  paint,
  unclearIn,
  type Ink,
  type Keep,
  type Picture,
  type Polygon,
  type Sampling,
} from '../../../lib/raster.ts';
import { headOf, WINNERS as LINE_ENDS, type HeadPens } from '../../../paint/line-ends/models.ts';
import { inked } from '../../../paint/line-ends/pixels.ts';
import { END_TYPES, type EndType } from '../../../paint/line-ends/probes.ts';
import {
  bordersOf,
  capOf,
  coverOf,
  dashesOf,
  diagonalsOf,
  insetOf,
  WINNERS as BORDERS,
  type Pen,
  type Point,
  type Rules as BorderRules,
  type Slanted,
} from '../borders/models.ts';
import { EMU_PER_POINT, ORIGIN, type Sketch } from '../borders/probes.ts';
import { PATTERN_WIDTH, SLIDE_WIDTH, type Hatched, type Question } from './probes.ts';

/** One answer to each question. `RIVALS` lists every other answer worth ruling out. */
export interface Rules {
  /** Up to which width a pen is drawn one pixel wide. */
  readonly pen: 'toOneAndAHalf' | 'belowOneAndAHalf' | 'toOne' | 'belowTwo' | 'never';
  /**
   * Which pens that is true of: solid ones with no head, whatever their rails; those with one rail;
   * dashed ones too, those with a gradient or a pattern, or those with a head.
   */
  readonly kinds: 'solid' | 'oneRail' | 'dashedToo' | 'brushedToo' | 'headedToo';
  /**
   * An inset pen is as thin as one twice its width, and then on its line; or as its own; or moved
   * half of it; or thin below a pixel.
   */
  readonly inset: 'doubled' | 'own' | 'moved' | 'belowOne';
  /** What an inset pen's rounds close, which C11 reads of no slanted one. */
  readonly rounds: BorderRules['inset'];
  /**
   * An inset pen with a gradient or a pattern counts its dashes in half its width and has no caps;
   * or in its own width; or has caps of that half; or is as any other.
   */
  readonly brushInset: 'halves' | 'own' | 'capped' | 'asPlain';
  /**
   * How such a line ends: in a point half a pixel on, flat, square half a pixel on, or as its cap
   * says.
   */
  readonly ends: 'pointed' | 'flat' | 'squared' | 'capped';
  /**
   * What a border's heads are sized from: its pen as it is written, a filled one from two units at
   * least; or a shape's pen, whole pixels and from two points; or its own from two points; or an open
   * arrow from two units too; or all from its own.
   */
  readonly heads: 'twoUnits' | 'asShapes' | 'twoPoints' | 'openToo' | 'own';
  /**
   * Up to what width a border with dashes or heads is one pixel wide: a unit, which its dashes are then
   * counted in; or in its own width; or an eighth of a point; or only where it has none.
   */
  readonly least: 'unit' | 'ownDashes' | 'eighth' | 'none';
  /**
   * What is counted of a pixel: 8 by 4 samples from its corner, or in the middle of theirs; its
   * area; or its centre.
   */
  readonly place: 'cornerSamples' | 'middleSamples' | 'area' | 'centre';
  /**
   * A corner is kept to the nearest 1/256 of a pixel, then to the sixteenth at or past it; or to
   * that as it is; or from the nearest 1/128 or 1/512; or left on its 1/256.
   */
  readonly corner: 'near256' | 'up' | 'near128' | 'near512' | 'fine';
  /**
   * A diagonal has a shape's pen (F3) between points whole pixels from the table's corner; or from
   * the slide's; or on the grid; or with no half pixel for an odd one; or a border's.
   */
  readonly slant: 'fromTable' | 'fromSlide' | 'onGrid' | 'unmoved' | 'asBorders';
  /**
   * A solid diagonal one pixel wide is what a square on its corner sweeps, whatever its cap; or a
   * pixel down every column, or across it; or that with its cap; or a dashed or inset one is too.
   */
  readonly hair: 'diamond' | 'band' | 'across' | 'capped' | 'dashedToo';
  /**
   * How far past its end a square cap takes a wider diagonal: half its pen in whole pixels, half
   * its written width, or nothing.
   */
  readonly square: 'halfPen' | 'halfWritten' | 'nothing';
  /**
   * A line with a gradient or a pattern lies as a diagonal does, as wide as it is written and over
   * all others; or with one of these otherwise.
   */
  readonly brush: 'asDiagonals' | 'wholePen' | 'unmoved' | 'fromSlide' | 'onGrid' | 'asBorders';
  /**
   * Which pixels a fill takes: those whose centre it covers, its first edge in and its last out; or
   * the reverse; or all it touches; or a share of them.
   */
  readonly fillEdge: 'centres' | 'centresOtherWay' | 'touched' | 'shared';
  /**
   * A fill's edge is kept on the nearest sixteenth of a pixel; or as a line's corner is; or on the
   * nearest 1/32 or eighth; or where it is written.
   */
  readonly fillCorner: 'sixteenth' | 'asLines' | 'thirtySecond' | 'eighth' | 'asWritten';
  /**
   * What a pattern starts at: the slide; what it fills; the table or group; or what it fills,
   * turning with it.
   */
  readonly pattern: 'slide' | 'own' | 'within' | 'turning';
}

export const WINNERS: Rules = {
  pen: 'toOneAndAHalf',
  kinds: 'solid',
  inset: 'doubled',
  rounds: BORDERS.inset,
  brushInset: 'halves',
  ends: 'pointed',
  heads: 'twoUnits',
  least: 'unit',
  place: 'cornerSamples',
  corner: 'near256',
  slant: 'fromTable',
  hair: 'diamond',
  square: 'halfPen',
  brush: 'asDiagonals',
  fillEdge: 'centres',
  fillCorner: 'sixteenth',
  pattern: 'slide',
};

export const RIVALS: { readonly [Q in Question]: readonly Rules[Q][] } = {
  pen: ['belowOneAndAHalf', 'toOne', 'belowTwo', 'never'],
  kinds: ['oneRail', 'dashedToo', 'brushedToo', 'headedToo'],
  inset: ['own', 'moved', 'belowOne'],
  rounds: ['bandRounds', 'wholeRounds', 'own'],
  brushInset: ['own', 'capped', 'asPlain'],
  ends: ['flat', 'squared', 'capped'],
  heads: ['asShapes', 'twoPoints', 'openToo', 'own'],
  least: ['ownDashes', 'eighth', 'none'],
  place: ['middleSamples', 'area', 'centre'],
  corner: ['up', 'near128', 'near512', 'fine'],
  slant: ['fromSlide', 'onGrid', 'unmoved', 'asBorders'],
  hair: ['band', 'across', 'capped', 'dashedToo'],
  square: ['halfWritten', 'nothing'],
  brush: ['wholePen', 'unmoved', 'fromSlide', 'onGrid', 'asBorders'],
  fillEdge: ['centresOtherWay', 'touched', 'shared'],
  fillCorner: ['asLines', 'thirtySecond', 'eighth', 'asWritten'],
  pattern: ['own', 'within', 'turning'],
};

/* -------------------------------------------------------------------------- */
/* pictures                                                                   */
/* -------------------------------------------------------------------------- */

/** What a pixel is weighed by under each reading of it. */
const SAMPLING: Readonly<Record<Rules['place'], Sampling>> = {
  cornerSamples: EXPORT_SAMPLING,
  middleSamples: { ...EXPORT_SAMPLING, inset: 0.5 },
  area: { across: 64, down: 64, inset: 0.5 },
  centre: { across: 1, down: 1, inset: 0.5 },
};

/** A coordinate as each reading of `corner` keeps it; `up` takes a sum's noise off a tie. */
const KEEPING: Readonly<Record<Rules['corner'], Keep>> = {
  near256: kept,
  up: (v) => Math.ceil(v * 16 - 1e-6) / 16,
  near128: (v) => Math.ceil(Math.round(v * 128) / 8) / 16,
  near512: (v) => Math.ceil(Math.round(v * 512) / 32) / 16,
  fine: (v) => Math.round(v * 256) / 256,
};

/**
 * A fill's edge as each reading of `fillCorner` keeps it; `asWritten` takes a sum's noise off it.
 */
const FILL_KEEPING: Readonly<Record<Rules['fillCorner'], Keep>> = {
  sixteenth: (v) => Math.round(v * 16) / 16,
  asLines: kept,
  thirtySecond: (v) => Math.round(v * 32) / 32,
  eighth: (v) => Math.round(v * 8) / 8,
  asWritten: (v) => Math.round(v * 2 ** 20) / 2 ** 20,
};

/** Figures painted as one, their corners kept. */
interface Layer {
  readonly polygons: readonly Polygon[];
  readonly ink: Ink;
}

/** Room round a table for the widest border and what a line's end adds, in points. */
const MARGIN = 10;

function pageRound(table: Sketch, scale: number): Picture {
  const { x, y } = table.origin ?? ORIGIN;
  const sum = (sizes: readonly number[]): number => sizes.reduce((a, b) => a + b, 0);
  const [left, top] = [x - MARGIN, y - MARGIN].map((v) => Math.floor(v * scale)) as [
    number,
    number,
  ];
  const right = Math.ceil((x + sum(table.cols) + MARGIN) * scale);
  const bottom = Math.ceil((y + sum(table.rows) + MARGIN) * scale);
  return blankPicture(left, top, right, bottom);
}

/* -------------------------------------------------------------------------- */
/* strokes                                                                    */
/* -------------------------------------------------------------------------- */

/**
 * A pen along a line, in pixels: its first rail is on the left of travel, or on the right where
 * `side` is -1.
 */
interface Course {
  readonly pen: Pen;
  readonly width: number;
  /** What its dashes are counted in, where that is not its width. */
  readonly unit?: number;
  readonly start: Point;
  readonly end: Point;
  readonly side: 1 | -1;
  readonly sizing: Sizing;
}

/** The pens each type of head on a line is drawn with, and those that say where the line stops. */
type Sizing = (type: EndType) => { readonly head: HeadPens; readonly line: HeadPens };

/** A course's direction, and the point so far along it and across it. */
function axesOf({ start, end, side }: Course) {
  const length = Math.hypot(end[0] - start[0], end[1] - start[1]);
  const [ux, uy] = [(end[0] - start[0]) / length, (end[1] - start[1]) / length];
  const at = (along: number, across: number): Point => [
    start[0] + ux * along - side * uy * across,
    start[1] + uy * along + side * ux * across,
  ];
  return { length, ux, uy, at };
}

const keptOn = (figure: readonly Point[], keep: Keep): Polygon =>
  figure.map(([x, y]) => [keep(x), keep(y)]);

/** C11's rules, by which a line's dashes, its caps and its rounds are. */
const strokeRules = ({ rounds }: Rules): BorderRules => ({ ...BORDERS, inset: rounds });

/** Whether a pen has one colour, and neither a gradient nor a pattern. */
const isPlain = ({ line }: Pen): boolean => line.fill.type === 'solid';

/** The pen that a course's dashes and its caps are counted in. */
function countedPen({ pen, width }: Course, { brushInset }: Rules): Pen {
  const { line } = pen;
  if (isPlain(pen) || line.algn !== 'in' || brushInset === 'asPlain') return { ...pen, w: width };
  const cap = brushInset === 'capped' ? line.cap : 'flat';
  return {
    ...pen,
    line: { ...line, algn: 'ctr', cap },
    w: brushInset === 'own' ? width : width / 2,
  };
}

/** A head as it is drawn, and how far short of its end the line stops for it. */
interface Headed {
  readonly cut: number;
  readonly figures: readonly Polygon[];
}

/** Which head a pen has at an end, if any: an open arrow of no width is none. */
const headAt = ({ line, w }: Pen, at: 'headEnd' | 'tailEnd'): EndType | undefined =>
  END_TYPES.find((type) => type === line[at]?.type && (w > 0 || type !== 'arrow'));
const isHeaded = (pen: Pen): boolean =>
  headAt(pen, 'headEnd') !== undefined || headAt(pen, 'tailEnd') !== undefined;

/** The heads at a line's start and its end, each a shape's of the pens `sizing` gives it (C13). */
function headsOf(course: Course, keep: Keep): readonly [Headed | null, Headed | null] {
  const { pen, sizing } = course;
  const { length, at } = axesOf(course);
  const one = (
    of: 'headEnd' | 'tailEnd',
    place: (back: number, side: number) => Point,
  ): Headed | null => {
    const [end, type] = [pen.line[of], headAt(pen, of)];
    if (end === null || type === undefined) return null;
    const pens = sizing(type);
    const head = headOf({ ...end, type }, pens.head, undefined, LINE_ENDS);
    const { cut } = headOf({ ...end, type }, pens.line, undefined, LINE_ENDS);
    // An open arrow's corner is where its line stops.
    const moved = type === 'arrow' ? cut - head.cut : 0;
    const points = head.points.map(([back, side]) => place(back + moved, side));
    return { cut, figures: inked({ ...head, points }, LINE_ENDS, keep) };
  };
  return [one('headEnd', at), one('tailEnd', (back, side) => at(length - back, -side))];
}

/**
 * A course's rails along every stretch of it that its heads leave, and half a disc at both ends of each
 * under a round cap (C11, `cap` and `inset`); then its heads.
 */
function strokedFigures(course: Course, rules: Rules, keep: Keep): Polygon[] {
  const { pen, width, unit } = course;
  const { length, ux, uy, at } = axesOf(course);
  const [head, tail] = headsOf(course, keep);
  const counted = countedPen(course, rules);
  const cover = coverOf(counted, strokeRules(rules));
  const half = cover.width / 2;
  const cap = counted.line.cap === 'rnd' ? half : 0;
  const inset = insetOf({ ...pen, w: width }, BORDERS);
  const outwards = Math.atan2(-uy, -ux);
  // A square cap is dropped under a head and a round one is not (C13, `cap`).
  const past = (under: Headed | null): number =>
    under !== null && cap === 0 ? 0 : capOf(counted, strokeRules(rules));
  const from = head?.cut ?? 0;
  const stretches = dashesOf(
    { pen: { ...counted, w: unit ?? counted.w }, from, to: length - (tail?.cut ?? 0), phase: from },
    strokeRules(rules),
    [past(head), past(tail)],
  );
  const lines = stretches.flatMap(([start, end]) => {
    const [a, b] = [start + cap, end - cap];
    const rails = compoundRails(pen.line.cmpd, width, 'ctr').map((rail) => {
      const near = inset + rail.offset - rail.width / 2;
      const far = near + rail.width;
      return keptOn([at(a, near), at(b, near), at(b, far), at(a, far)], keep);
    });
    if (cap === 0) return rails;
    const discs = [
      halfTurn(at(a, cover.offset), outwards, half, keep),
      halfTurn(at(b, cover.offset), outwards + Math.PI, half, keep),
    ];
    return [...rails, ...discs];
  });
  return [...lines, ...(head?.figures ?? []), ...(tail?.figures ?? [])];
}

/* -------------------------------------------------------------------------- */
/* a shape's pen                                                              */
/* -------------------------------------------------------------------------- */

/** A pen in whole pixels, as a shape's is (F3). */
const wholePen = (width: number): number => Math.max(1, Math.floor(width + 0.5));
/** How far right and down a pen of `width` whole pixels is moved. */
const oddShift = (width: number): number => (width % 2 === 1 ? 0.5 : 0);
/** The nearest whole number, a half away from zero; a millionth takes a sum's noise off a half. */
const nearest = (v: number): number => Math.sign(v) * Math.floor(Math.abs(v) + 0.5 + 1e-6);

type Corner = Readonly<Record<'x' | 'y', number>>;
const SLIDE: Corner = { x: 0, y: 0 };

/** Points in pixels, and moved: whole ones from a corner, or where they are written. */
const placing =
  (corner: Corner | null, scale: number, moved: number) =>
  ([x, y]: Point): Point => {
    if (corner === null) return [x * scale + moved, y * scale + moved];
    const whole = (v: number, start: number): number =>
      start * scale + nearest((v - start) * scale) + moved;
    return [whole(x, corner.x), whole(y, corner.y)];
  };

/** How wide a pen is that a line is one side of, in points. */
const penRound = ({ w, line }: Pen): number => (line.algn === 'in' ? 2 : 1) * w;

/** What PowerPoint counts a pen in, in points: 2^24 ten-thousandths of an EMU. */
const UNIT = 1677.7216 / EMU_PER_POINT;

/**
 * How a shape's heads are sized: from `drawn` pixels, or two points where the pen is no wider. Where a
 * pixel is less than two units, a filled one on a line that wide is as much larger.
 */
const shapeSizing =
  (pen: Pen, drawn: number, scale: number, { heads }: Rules): Sizing =>
  (type) => {
    const line = { size: penRound(pen) > 2 ? drawn : Math.max(2 * scale, 1), stroke: drawn };
    const isLeast = heads === 'twoUnits' && isPlain(pen) && drawn === 1 && type !== 'arrow';
    const more = isLeast ? Math.max(1, 2 * UNIT * scale) : 1;
    return { head: { ...line, size: line.size * more }, line };
  };

/** What a probe's pen paints: each has one grey throughout, and some are half clear. */
function inkOf({ line }: Pen): Ink {
  const fill = JSON.stringify(line.fill);
  const level = parseInt(/"hex":"(\w\w)/.exec(fill)?.[1] ?? '', 16);
  return { level, alpha: fill.includes('"alpha"') ? 0.5 : 1 };
}

/** A line with a gradient or a pattern: placed by a shape's pen, and as wide as it is written. */
function brushedFigures(
  { pen, from, to, side }: Pick<Slanted, 'pen' | 'from' | 'to' | 'side'>,
  corner: Corner,
  scale: number,
  rules: Rules,
  keep: Keep,
): Polygon[] {
  const written = pen.w * scale;
  const moved = rules.brush === 'unmoved' ? 0 : oddShift(wholePen(written));
  const base = { fromSlide: SLIDE, onGrid: null, asBorders: null };
  const placed = placing(
    rules.brush in base ? base[rules.brush as keyof typeof base] : corner,
    scale,
    rules.brush === 'asBorders' ? 0 : moved,
  );
  const width = rules.brush === 'wholePen' ? wholePen(written) : written;
  const sizing = shapeSizing(pen, penRound({ ...pen, w: width }), scale, rules);
  const course = { pen, width, start: placed(from), end: placed(to), side, sizing };
  return strokedFigures(course, rules, keep);
}

/* -------------------------------------------------------------------------- */
/* borders                                                                    */
/* -------------------------------------------------------------------------- */

type Border = ReturnType<typeof bordersOf>[number];

function thin(pen: Pen, scale: number, rules: Rules): boolean {
  const { dash, cmpd, algn } = pen.line;
  const width = pen.w * scale * (algn === 'in' && rules.inset === 'doubled' ? 2 : 1);
  const dashed = dash !== null && dash.length > 0;
  if (dashed && rules.kinds !== 'dashedToo') return false;
  if (isHeaded(pen) && rules.kinds !== 'headedToo') return false;
  if (!isPlain(pen) && rules.kinds !== 'brushedToo') return false;
  if (cmpd !== 'sng' && rules.kinds === 'oneRail') return false;
  if (algn === 'in' && rules.inset === 'belowOne') return width < 1 - 1e-6;
  switch (rules.pen) {
    case 'toOneAndAHalf':
      return width < 1.5 + 1e-6;
    case 'belowOneAndAHalf':
      return width < 1.5 - 1e-6;
    case 'toOne':
      return width < 1 + 1e-6;
    case 'belowTwo':
      return width < 2 - 1e-6;
    case 'never':
      return false;
  }
}

/** Whether a border with dashes or heads is one pixel wide at any scale. */
function isLeast(pen: Pen, { least }: Rules): boolean {
  if (least === 'none') return pen.w === 0;
  return penRound(pen) <= (least === 'eighth' ? 1 / 8 : UNIT);
}

/** What a border's heads of a type are sized from, in pixels. */
function headSize(pen: Pen, type: EndType, scale: number, { heads }: Rules): number {
  const own = penRound(pen) * scale;
  const units = Math.max(own, 2 * UNIT * scale);
  switch (heads) {
    case 'twoUnits':
      return type === 'arrow' ? own : units;
    case 'openToo':
      return units;
    case 'twoPoints':
      return Math.max(own, 2 * scale);
    case 'asShapes':
      return penRound(pen) > 2 ? wholePen(own) : 2 * scale;
    case 'own':
      return own;
  }
}

/**
 * How a border's heads are sized. One that is a pixel wide at any scale stops for them as a pen of one
 * unit does, and for an open arrow as its own.
 */
const borderSizing =
  (pen: Pen, drawn: number, isHair: boolean, scale: number, rules: Rules): Sizing =>
  (type) => {
    const head = { size: headSize(pen, type, scale, rules), stroke: drawn };
    if (!isHair) return { head, line: head };
    return { head, line: { size: UNIT * scale, stroke: penRound(pen) * scale } };
  };

/** A line one pixel wide from `from` to `to`, with the ends the rule gives it. */
function hairline({ stroke, middle }: Border, scale: number, rules: Rules): Point[] {
  const { axis, pen } = stroke;
  const cap = rules.ends === 'capped' && pen.line.cap !== 'flat' ? (pen.w * scale) / 2 : 0;
  const more = cap + (rules.ends === 'squared' ? 0.5 : 0);
  const [from, to] = [stroke.from * scale - more, stroke.to * scale + more];
  const tip = rules.ends === 'pointed' ? 0.5 : 0;
  const inset = rules.inset === 'moved' ? insetOf(pen, BORDERS) : 0;
  const m = (middle + (axis === 'h' ? inset : -inset)) * scale;
  const along: readonly Point[] = [
    [from, m - 0.5],
    [to, m - 0.5],
    [to + tip, m],
    [to, m + 0.5],
    [from, m + 0.5],
    [from - tip, m],
  ];
  return along.map(([u, v]) => (axis === 'h' ? [u, v] : [v, u]));
}

/** A figure's corners half a pixel from its line, either way. */
function widened(figure: Polygon, axis: 'h' | 'v', middle: number): Point[] {
  const side = (v: number): number => (v < middle ? middle - 0.5 : middle + 0.5);
  return figure.map(([x, y]) => (axis === 'h' ? [x, side(y)] : [side(x), y]));
}

function borderFigures(
  border: Border,
  corner: Corner,
  scale: number,
  rules: Rules,
  keep: Keep,
): Polygon[] {
  const { stroke, middle } = border;
  const { axis, pen } = stroke;
  const [from, to] = [stroke.from, stroke.to].map((along): Point =>
    axis === 'h' ? [along, middle] : [middle, along],
  ) as [Point, Point];
  const isThin = thin(pen, scale, rules);
  if (!isPlain(pen) && !isThin) {
    return brushedFigures({ pen, from, to, side: 1 }, corner, scale, rules, keep);
  }
  const written = placing(null, scale, 0);
  const dashed = (pen.line.dash?.length ?? 0) > 0;
  const isHair = (dashed || isHeaded(pen)) && isLeast(pen, rules);
  const width = isHair || (isThin && isHeaded(pen)) ? 1 : pen.w * scale;
  const course: Course = {
    pen,
    width,
    ...(isHair && rules.least !== 'ownDashes' ? { unit: UNIT * scale } : {}),
    start: written(from),
    end: written(to),
    side: 1,
    sizing: borderSizing(pen, penRound({ ...pen, w: width }), isHair, scale, rules),
  };
  // Of an inset pen that thin only the heads are drawn.
  if (isHair && pen.line.algn === 'in') {
    return headsOf(course, keep).flatMap((head) => head?.figures ?? []);
  }
  if (!isThin || isHair || isHeaded(pen)) return strokedFigures(course, rules, keep);
  if (!dashed) return [keptOn(hairline(border, scale, rules), keep)];
  return strokedFigures(course, rules, (v) => v).map((one) =>
    keptOn(widened(one, axis, middle * scale), keep),
  );
}

/** Those of a table's borders whose pen is one of `these`. */
function borderLayers(
  table: Sketch,
  scale: number,
  rules: Rules,
  keep: Keep,
  these: (pen: Pen) => boolean,
): Layer[] {
  return bordersOf(table)
    .filter(({ stroke }) => these(stroke.pen))
    .map((border) => ({
      polygons: borderFigures(border, table.origin ?? ORIGIN, scale, rules, keep),
      ink: inkOf(border.stroke.pen),
    }));
}

/* -------------------------------------------------------------------------- */
/* diagonals                                                                  */
/* -------------------------------------------------------------------------- */

/** A stretch of a diagonal one pixel wide. */
function hairOf(course: Course, [from, to]: Point, rules: Rules): Point[] {
  const { ux, uy, at } = axesOf(course);
  const [a, b] = [at(from, 0), at(to, 0)];
  const flat = Math.abs(ux) >= Math.abs(uy);
  const [nx, ny] = rules.hair === 'across' ? [-uy / 2, ux / 2] : flat ? [0, 0.5] : [0.5, 0];
  const corner = ([x, y]: Point, way: 1 | -1): Point => [x + way * nx, y + way * ny];
  const sides = [corner(a, -1), corner(b, -1), corner(b, 1), corner(a, 1)] as const;
  if (rules.hair === 'across' || rules.hair === 'band') return [...sides];
  const [tx, ty] = flat ? [Math.sign(ux) / 2, 0] : [0, Math.sign(uy) / 2];
  return [sides[0], sides[1], [b[0] + tx, b[1] + ty], sides[2], sides[3], [a[0] - tx, a[1] - ty]];
}

const capped = (pen: Pen, cap: Pen['line']['cap']): Pen => ({
  ...pen,
  line: { ...pen.line, cap },
});

/**
 * A diagonal's rails in pixels, or the one figure each stretch of it is where it is a pixel wide.
 */
function slantedFigures(
  one: Slanted,
  corner: Corner,
  scale: number,
  rules: Rules,
  keep: Keep,
): Polygon[] {
  const { pen, from, to, side } = one;
  if (!isPlain(pen)) return brushedFigures(one, corner, scale, rules, keep);
  const written = pen.w * scale;
  const shaped = rules.slant !== 'asBorders';
  const width = shaped ? wholePen(written) : thin(pen, scale, rules) ? 1 : written;
  const moved = shaped && rules.slant !== 'unmoved' ? oddShift(width) : 0;
  const base = rules.slant === 'fromSlide' ? SLIDE : corner;
  const placed = placing(rules.slant === 'onGrid' || !shaped ? null : base, scale, moved);
  const sizing = shapeSizing(pen, penRound({ ...pen, w: width }), scale, rules);
  const course: Course = { pen, width, start: placed(from), end: placed(to), side, sizing };
  const plain = (pen.line.dash?.length ?? 0) === 0 && pen.line.algn !== 'in' && !isHeaded(pen);
  if (shaped && width === 1 && (plain || rules.hair === 'dashedToo')) {
    const cap = rules.hair === 'capped' && pen.line.cap === 'sq' ? 'sq' : 'flat';
    const hair = { ...course, pen: capped(pen, cap) };
    const all = { pen: countedPen(hair, rules), from: 0, to: axesOf(hair).length, phase: 0 };
    return dashesOf(all, strokeRules(rules)).map((stretch) =>
      keptOn(hairOf(hair, stretch, rules), keep),
    );
  }
  if (pen.line.cap !== 'sq' || rules.square === 'halfPen') {
    return strokedFigures(course, rules, keep);
  }
  const past = rules.square === 'halfWritten' ? written / 2 : 0;
  const { length, at } = axesOf(course);
  return strokedFigures(
    { ...course, pen: capped(pen, 'flat'), start: at(-past, 0), end: at(length + past, 0) },
    rules,
    keep,
  );
}

const diagonalLayers = (table: Sketch, scale: number, rules: Rules, keep: Keep): Layer[] =>
  diagonalsOf(table).map((one) => ({
    polygons: slantedFigures(one, table.origin ?? ORIGIN, scale, rules, keep),
    ink: inkOf(one.pen),
  }));

/* -------------------------------------------------------------------------- */
/* fills                                                                      */
/* -------------------------------------------------------------------------- */

/**
 * A grey and the sides of what has it: left, top, right, bottom, in pixels before they are kept.
 */
interface Filled {
  readonly level: number;
  readonly box: readonly [number, number, number, number];
}

/** A table's background, then each of its cells that is filled. */
function fillsOf(table: Sketch, scale: number): Filled[] {
  const { x, y } = table.origin ?? ORIGIN;
  const edges = (sizes: readonly number[], from: number): number[] =>
    sizes.reduce<number[]>((all, size) => [...all, (all.at(-1) ?? 0) + size], [from]);
  const [xs, ys] = [edges(table.cols, x), edges(table.rows, y)].map((all) =>
    all.map((v) => v * scale),
  ) as [number[], number[]];
  const filled = (markup: string, box: Filled['box']): Filled[] => {
    const ink = /val="(\w{6})"/.exec(markup)?.[1];
    return ink === undefined ? [] : [{ level: parseInt(ink.slice(0, 2), 16), box }];
  };
  return [
    ...filled(table.tblPr ?? '', [xs[0] ?? 0, ys[0] ?? 0, xs.at(-1) ?? 0, ys.at(-1) ?? 0]),
    ...table.rows.flatMap((_, row) =>
      table.cols.flatMap((_, col) =>
        filled(table.fill?.(row, col) ?? '', [
          xs[col] ?? 0,
          ys[row] ?? 0,
          xs[col + 1] ?? 0,
          ys[row + 1] ?? 0,
        ]),
      ),
    ),
  ];
}

function paintFills(page: Picture, table: Sketch, scale: number, rules: Rules): void {
  const pixels = (from: number, to: number): [number, number] => {
    if (rules.fillEdge === 'touched') return [Math.floor(from), Math.ceil(to)];
    if (rules.fillEdge === 'centresOtherWay') return [Math.floor(from + 0.5), Math.floor(to + 0.5)];
    return [Math.ceil(from - 0.5), Math.ceil(to - 0.5)];
  };
  for (const { level, box } of fillsOf(table, scale)) {
    const [l, t, r, b] = box.map(FILL_KEEPING[rules.fillCorner]) as [
      number,
      number,
      number,
      number,
    ];
    if (rules.fillEdge === 'shared') {
      const corners: Polygon = [
        [l, t],
        [r, t],
        [r, b],
        [l, b],
      ];
      paint(page, [corners], { level, alpha: 1 });
      continue;
    }
    const [[left, right], [top, bottom]] = [pixels(l, r), pixels(t, b)];
    for (let row = top; row < bottom; row++) {
      const start = (row - page.top) * page.width - page.left;
      page.grey.fill(level, start + left, start + right);
    }
  }
}

/* -------------------------------------------------------------------------- */
/* patterns                                                                   */
/* -------------------------------------------------------------------------- */

/** How far inside its edge a pattern is read, in pixels. */
const INSIDE = 2;

/**
 * Each pixel a pattern covers and the grey it is there, at the width a tile's pixel is one of the
 * export's.
 */
export function* hatchedPixels(
  area: Hatched,
  rule: Rules['pattern'],
): Generator<readonly [x: number, y: number, grey: number]> {
  const scale = PATTERN_WIDTH / SLIDE_WIDTH;
  const tile = PATTERN_TILES[area.prst];
  if (tile === undefined) throw new Error(`no tile called ${area.prst}`);
  const [l, t, r, b] = area.box.map((v) => v * scale) as [number, number, number, number];
  const [cx, cy] = [(l + r) / 2, (t + b) / 2];
  const reach = Math.ceil(Math.hypot(r - l, b - t) / 2);
  const turn = (-area.degrees * Math.PI) / 180;
  for (let y = Math.floor(cy - reach); y <= cy + reach; y++) {
    for (let x = Math.floor(cx - reach); x <= cx + reach; x++) {
      const [dx, dy] = [x + 0.5 - cx, y + 0.5 - cy];
      const u = (dx * Math.cos(turn) - dy * Math.sin(turn)) * (area.flipH ? -1 : 1) + cx;
      const v = (dx * Math.sin(turn) + dy * Math.cos(turn)) * (area.flipV ? -1 : 1) + cy;
      if (u < l + INSIDE || u > r - INSIDE || v < t + INSIDE || v > b - INSIDE) continue;
      const [col, row] = ((): [number, number] => {
        switch (rule) {
          case 'slide':
            return [x, y];
          case 'own':
            return [x - Math.round(l), y - Math.round(t)];
          case 'within':
            return [x - Math.round(area.within[0] * scale), y - Math.round(area.within[1] * scale)];
          case 'turning':
            return [Math.floor(u - l), Math.floor(v - t)];
        }
      })();
      const at =
        (((row % tile.h) + tile.h) % tile.h) * tile.w + (((col % tile.w) + tile.w) % tile.w);
      yield [x, y, 255 - parseInt(tile.cover.slice(at * 2, at * 2 + 2), 16)];
    }
  }
}

/** A table's borders, its diagonals, and its borders with a gradient or a pattern. */
function layersOf(table: Sketch, scale: number, rules: Rules, keep: Keep): Layer[] {
  const isLast = (pen: Pen): boolean => !isPlain(pen) && rules.brush !== 'asBorders';
  return [
    ...borderLayers(table, scale, rules, keep, (pen) => !isLast(pen)),
    ...diagonalLayers(table, scale, rules, keep),
    ...borderLayers(table, scale, rules, keep, isLast),
  ];
}

/** The picture `rules` would paint of a table: its fills, then its lines. */
export function draw(
  table: Sketch,
  scale: number,
  rules: Rules,
  keep: Keep = KEEPING[rules.corner],
): Picture {
  const page = pageRound(table, scale);
  paintFills(page, table, scale, rules);
  for (const { polygons, ink } of layersOf(table, scale, rules, keep)) {
    paint(page, polygons, ink, SAMPLING[rules.place]);
  }
  return page;
}

/**
 * The coordinates of a table's borders and diagonals under `rules` that lie where their keeping
 * turns.
 */
export const unclearOf = (table: Sketch, scale: number, rules: Rules): number[] =>
  unclearIn((keep) => {
    layersOf(table, scale, rules, keep);
  });
