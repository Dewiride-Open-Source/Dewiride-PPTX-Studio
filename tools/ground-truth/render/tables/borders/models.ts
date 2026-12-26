/**
 * The readings C11's probes are scored against: each rule, its rivals, and what either draws.
 *
 * Lengths are points on the slide. Which pen an edge has is C9's question, so the model answers it.
 */

import {
  parseTable,
  tableCellDiagonals,
  tableEdgeLine,
  tableGrid,
  type GridCell,
  type Table,
  type TableGrid,
} from '../../../../../packages/model/dist/index.js';
import {
  compoundRails,
  dashArray,
  DEFAULT_LINE_WIDTH,
  resolveLine,
  type Line,
  type ResolvedLine,
  type StrokeRail,
} from '../../../../../packages/paint/dist/index.js';
import { firstChild, parseXmlString } from '../../../../../packages/xml/dist/index.js';
import { SCHEME_ONE } from '../../../lib/sheet-pptx.ts';
import {
  EMU_PER_POINT,
  ORIGIN,
  SHADOW,
  SHADOW_OFFSET,
  tableXml,
  textAt,
  type Probe,
  type Question,
  type Sketch,
} from './probes.ts';

export type Point = readonly [number, number];

/**
 * A painted figure by its colour and corners; a ramp is one figure, however many strips it is cut
 * into.
 */
export interface Mark {
  readonly ink: string;
  readonly corners: readonly Point[];
}
export type Painted = Mark | { readonly text: string };
/** The ink of a gradient that runs rightwards, and of one that runs down. */
export const RAMP = 'ramp';
export const RAMP_DOWN = 'ramp down';
const isRamped = (ink: string): boolean => ink === RAMP || ink === RAMP_DOWN;
/** The ink of a pen with a pattern, which only C12 reads. */
const HATCH = 'hatch';

/* -------------------------------------------------------------------------- */
/* the rules                                                                  */
/* -------------------------------------------------------------------------- */

/** One answer to each question. `RIVALS` lists every other answer worth ruling out. */
export interface Rules {
  /** How far past the last grid point a border that stops there runs. */
  readonly end: 'halfWidest' | 'halfNarrowest' | 'halfBefore' | 'halfOwn' | 'point';
  /**
   * Where two widths in one line meet: the wider runs on over the narrower, or both stop or go on.
   */
  readonly meet: 'widerRunsOn' | 'point' | 'bothRunOn';
  /**
   * What one stroke is: neighbours whose pens are written alike, or look alike, each edge, or the
   * whole line.
   */
  readonly run: 'written' | 'look' | 'edge' | 'line';
  /**
   * A round cap closes each dash over the whole pen, and a square one the line, from its last dash
   * where that is half a pen off at most.
   */
  readonly cap:
    'wholePen' | 'railByRail' | 'lineEnds' | 'onDash' | 'everyDash' | 'grownDash' | 'nothing';
  /** Which side of its line a compound pen's first rail is on. */
  readonly compound: 'left' | 'right' | 'outside' | 'topLeft' | 'single';
  /**
   * No `@w` is 0.75 pt and zero is a hairline no crossing line lengthens; or 1 pt, or zero is as
   * any other.
   */
  readonly width: 'asShapes' | 'onePoint' | 'zeroRunsOn' | 'zeroIsNothing' | 'zeroIsDefault';
  /**
   * `@algn="in"` and arrowheads: honoured, ignored, inset to the left, or heads on a line as long
   * as ever, or on one dashed from its own start.
   */
  readonly extras: 'honoured' | 'ignored' | 'insetLeft' | 'fullLength' | 'dashedFromStart';
  /**
   * An inset pen's dashes, caps and heads are those of a pen twice as wide, whose rounds close one
   * rail by itself and several together.
   */
  readonly inset: 'doubled' | 'bandRounds' | 'wholeRounds' | 'own' | 'headsOnly';
  readonly order:
    'acrossLast' | 'downLast' | 'outlineFirst' | 'cellByCell' | 'diagonalsFirst' | 'textFirst';
  /**
   * When a border with a ramp is painted: after the diagonals, after the plain borders, or in its
   * place.
   */
  readonly ramps: 'last' | 'afterBorders' | 'inPlace';
  /**
   * The rectangle a ramp is laid over: what is painted, each grid edge or position, or the table.
   */
  readonly box: 'own' | 'edge' | 'table';
  /** What a ramp's angle is from: the slide's right, or the way its line runs. */
  readonly way: 'slide' | 'line';
  /** Where a diagonal runs to: the grid's corners, or the corners its cell's borders leave. */
  readonly diagonal: 'grid' | 'inside';
  /**
   * How the rising diagonal is drawn: the falling one mirrored, or a line of its own from either
   * end.
   */
  readonly rising: 'mirrored' | 'upwards' | 'downwards';
  /**
   * Where a diagonal starts: at its row's own start, right in a right-to-left table, or at the
   * left.
   */
  readonly lead: 'rowStart' | 'left';
  /** What a table's shadow is of. */
  readonly effects: 'paint' | 'text' | 'fills' | 'background';
  /**
   * The order texts are painted in: row by row with the right one first; or the last column first,
   * which is at the left of a right-to-left table; or as written; or column by column; or from the
   * last cell to the first.
   */
  readonly texts: 'rightFirst' | 'lastColumnFirst' | 'asWritten' | 'byColumns' | 'backwards';
}

export const WINNERS: Rules = {
  end: 'halfWidest',
  meet: 'widerRunsOn',
  run: 'written',
  cap: 'wholePen',
  compound: 'left',
  width: 'asShapes',
  extras: 'honoured',
  inset: 'doubled',
  order: 'acrossLast',
  ramps: 'last',
  box: 'own',
  way: 'slide',
  diagonal: 'grid',
  rising: 'mirrored',
  lead: 'rowStart',
  effects: 'paint',
  texts: 'rightFirst',
};

export const RIVALS: { readonly [Q in Question]: readonly Rules[Q][] } = {
  end: ['halfNarrowest', 'halfBefore', 'halfOwn', 'point'],
  meet: ['point', 'bothRunOn'],
  run: ['look', 'edge', 'line'],
  cap: ['railByRail', 'lineEnds', 'onDash', 'everyDash', 'grownDash', 'nothing'],
  compound: ['right', 'outside', 'topLeft', 'single'],
  width: ['onePoint', 'zeroRunsOn', 'zeroIsNothing', 'zeroIsDefault'],
  extras: ['ignored', 'insetLeft', 'fullLength', 'dashedFromStart'],
  inset: ['bandRounds', 'wholeRounds', 'own', 'headsOnly'],
  order: ['downLast', 'outlineFirst', 'cellByCell', 'diagonalsFirst', 'textFirst'],
  ramps: ['afterBorders', 'inPlace'],
  box: ['edge', 'table'],
  way: ['line'],
  diagonal: ['inside'],
  rising: ['upwards', 'downwards'],
  lead: ['left'],
  effects: ['text', 'fills', 'background'],
  texts: ['lastColumnFirst', 'asWritten', 'byColumns', 'backwards'],
};

/* -------------------------------------------------------------------------- */
/* the grid                                                                   */
/* -------------------------------------------------------------------------- */

interface Laid {
  readonly probe: Sketch;
  readonly table: Table;
  readonly grid: TableGrid;
  /**
   * The x of each column boundary, right to left in a right-to-left table, and the y of each row's.
   */
  readonly xs: readonly number[];
  readonly ys: readonly number[];
}

export interface Pen {
  readonly line: ResolvedLine;
  /** The line as the file writes it, with what it leaves out left out. */
  readonly written: Line;
  readonly ink: string;
  readonly w: number;
}

const NS_A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';

function laid(probe: Sketch): Laid {
  const element = firstChild(parseXmlString(`<x ${NS_A}>${tableXml(probe)}</x>`).root, 'a:tbl');
  if (element === undefined) throw new Error(`${probe.id} has no table`);
  const table = parseTable(element, probe.id);
  const { x, y } = probe.origin ?? ORIGIN;
  const along = (sizes: readonly number[], from: number, step: 1 | -1): number[] =>
    sizes.reduce<number[]>((all, size) => [...all, (all.at(-1) ?? 0) + step * size], [from]);
  const width = probe.cols.reduce((a, b) => a + b, 0);
  return {
    probe,
    table,
    grid: tableGrid(table),
    xs: probe.rtl === true ? along(probe.cols, x + width, -1) : along(probe.cols, x, 1),
    ys: along(probe.rows, y, 1),
  };
}

function widthOf({ w }: Line, resolved: number, rules: Rules): number | null {
  if (w === null) return rules.width === 'onePoint' ? 1 : resolved / EMU_PER_POINT;
  if (w > 0 || !['zeroIsNothing', 'zeroIsDefault'].includes(rules.width)) return w / EMU_PER_POINT;
  return rules.width === 'zeroIsNothing' ? null : DEFAULT_LINE_WIDTH / EMU_PER_POINT;
}

function penOf(written: Line | null, rules: Rules): Pen | null {
  if (written === null) return null;
  const line = resolveLine(written);
  const { fill } = line;
  const w = widthOf(written, line.width, rules);
  if (fill.type === 'none' || w === null) return null;
  const pen = { line, written, w };
  if (fill.type === 'gradient') {
    const degrees = fill.shade?.kind === 'linear' ? fill.shade.ang / 60000 : NaN;
    if (degrees !== 0 && degrees !== 90) throw new Error('a ramp here runs rightwards or down');
    return { ...pen, ink: degrees === 0 ? RAMP : RAMP_DOWN };
  }
  if (fill.type === 'pattern') return { ...pen, ink: HATCH };
  if (fill.type !== 'solid') throw new Error(`no probe has a ${fill.type} border`);
  if (fill.color.space === 'srgb') return { ...pen, ink: fill.color.hex };
  if (fill.color.space === 'scheme' && fill.color.name === 'accent1') {
    return { ...pen, ink: SCHEME_ONE.accent1 };
  }
  throw new Error(`no probe has a ${fill.color.space} border`);
}

/**
 * The pen on an edge, or `null` where the grid has none, no line is drawn there, or a merge covers
 * it.
 */
function penAt(
  { table, grid }: Laid,
  axis: 'h' | 'v',
  row: number,
  col: number,
  rules: Rules,
): Pen | null {
  const { rows, cols } = grid;
  const inside =
    row >= 0 && col >= 0 && (axis === 'h' ? row <= rows && col < cols : row < rows && col <= cols);
  if (!inside) return null;
  const line = tableEdgeLine(table, null, grid, { axis, row, col })?.value;
  if (line === undefined) return null;
  if (line.kind !== 'value') throw new Error('a direct border is a value');
  return penOf(line.value, rules);
}

/** Two pens a border runs through without a break. */
const samePen = (a: Pen, b: Pen, rules: Rules): boolean =>
  rules.run === 'look'
    ? a.ink === b.ink &&
      a.w === b.w &&
      a.line.cmpd === b.line.cmpd &&
      a.line.cap === b.line.cap &&
      JSON.stringify(a.line.dash ?? []) === JSON.stringify(b.line.dash ?? [])
    : JSON.stringify(a.written) === JSON.stringify(b.written);

/* -------------------------------------------------------------------------- */
/* the borders                                                                */
/* -------------------------------------------------------------------------- */

/** One stroke along a grid line, from `from` to `to`. */
export interface Stroke {
  readonly axis: 'h' | 'v';
  /** The boundary it lies on: a row's for `h`, a column's for `v`. */
  readonly at: number;
  readonly pen: Pen;
  readonly from: number;
  readonly to: number;
  /** Where its dashes are counted from. */
  readonly phase: number;
}

const other = (axis: 'h' | 'v'): 'h' | 'v' => (axis === 'h' ? 'v' : 'h');
const edgeAt = (on: Laid, axis: 'h' | 'v', at: number, k: number, rules: Rules): Pen | null =>
  axis === 'h' ? penAt(on, 'h', at, k, rules) : penAt(on, 'v', k, at, rules);

/** Half a pen, in whole EMU (C12, `ramp`). */
const halfPen = (w: number): number => Math.trunc((w * EMU_PER_POINT) / 2 + 1e-6) / EMU_PER_POINT;

/** Half the crossing line at the grid point after `k` edges, as the rule counts it. */
function crossing(
  on: Laid,
  axis: 'h' | 'v',
  at: number,
  k: number,
  own: Pen,
  rules: Rules,
): number {
  const halves = [at - 1, at].map((beside) =>
    halfPen(edgeAt(on, other(axis), k, beside, rules)?.w ?? 0),
  );
  const present = halves.filter((half) => half > 0);
  switch (rules.end) {
    case 'halfWidest':
      return Math.max(0, ...present);
    case 'halfNarrowest':
      return present.length === 0 ? 0 : Math.min(...present);
    case 'halfBefore':
      return halves[0] ?? 0;
    case 'halfOwn':
      return halfPen(own.w);
    case 'point':
      return 0;
  }
}

function strokesOn(on: Laid, axis: 'h' | 'v', at: number, rules: Rules): Stroke[] {
  const points = axis === 'h' ? on.xs : on.ys;
  const count = points.length - 1;
  const step = axis === 'h' && on.probe.rtl === true ? -1 : 1;
  const pens = Array.from({ length: count }, (_, k) => edgeAt(on, axis, at, k, rules));
  /** How far a pen passes the grid point after `k` edges, where `next` goes on from it. */
  const past = (pen: Pen, next: Pen | null, k: number): number => {
    if (pen.w === 0 && rules.width !== 'zeroRunsOn') return 0;
    const reach = crossing(on, axis, at, k, pen, rules);
    if (next === null) return reach;
    if (rules.meet === 'point' || next.w === pen.w) return 0;
    if (rules.meet === 'bothRunOn') return reach;
    return next.w < pen.w ? reach : -reach;
  };
  const out: Stroke[] = [];
  for (let k = 0; k < count; k++) {
    const pen = pens[k] ?? null;
    if (pen === null) continue;
    const before = pens[k - 1] ?? null;
    let last = k;
    while (rules.run !== 'edge') {
      const next = pens[last + 1] ?? null;
      if (next === null || !samePen(pen, next, rules)) break;
      last += 1;
    }
    const start = (points[k] ?? NaN) - step * past(pen, before, k);
    const stop = (points[last + 1] ?? NaN) + step * past(pen, pens[last + 1] ?? null, last + 1);
    const from = Math.min(start, stop);
    const previous = rules.run === 'line' && before !== null ? out.at(-1) : undefined;
    out.push({
      axis,
      at,
      pen,
      from,
      to: Math.max(start, stop),
      phase: previous?.phase ?? from,
    });
    k = last;
  }
  return out;
}

/**
 * A table's borders in the order they are painted, each with where its line lies and what it
 * paints.
 */
export function bordersOf(sketch: Sketch): readonly {
  readonly stroke: Stroke;
  readonly middle: number;
  readonly marks: readonly Mark[];
}[] {
  const on = laid(sketch);
  const { rows, cols } = on.grid;
  const inner = (axis: 'h' | 'v', count: number): ['h' | 'v', number][] =>
    Array.from({ length: count - 1 }, (_, i) => [axis, i + 1]);
  const lines: ['h' | 'v', number][] = [
    ...inner('v', cols),
    ...inner('h', rows),
    ['v', 0],
    ['v', cols],
    ['h', 0],
    ['h', rows],
  ];
  return lines.flatMap(([axis, at]) =>
    strokesOn(on, axis, at, WINNERS).map((stroke) => ({
      stroke,
      middle: (axis === 'h' ? on.ys : on.xs)[at] ?? NaN,
      marks: figures(on, stroke, WINNERS),
    })),
  );
}

/** One diagonal, with the grid corners it runs between. */
export interface Slanted {
  readonly pen: Pen;
  readonly from: Point;
  readonly to: Point;
  /** On which side of travel its first rail is: the left, or the right where it is -1. */
  readonly side: 1 | -1;
  readonly marks: readonly Mark[];
}

/** The diagonals of the cell at (row, col), the falling one first, as `rules` would draw them. */
function diagonalsAt(on: Laid, { row, col, rows, cols }: GridCell, rules: Rules): Slanted[] {
  const { table, grid, xs, ys, probe } = on;
  const { down, up } = tableCellDiagonals(table, grid, row, col);
  const inset = rules.diagonal === 'inside';
  const half = (axis: 'h' | 'v', r: number, c: number): number =>
    inset ? (penAt(on, axis, r, c, rules)?.w ?? 0) / 2 : 0;
  const [l, r] = [xs[col] ?? NaN, xs[col + cols] ?? NaN].sort((a, b) => a - b) as [number, number];
  const left = l + half('v', row, col);
  const right = r - half('v', row, col + cols);
  const top = (ys[row] ?? NaN) + half('h', row, col);
  const bottom = (ys[row + rows] ?? NaN) - half('h', row + rows, col);
  // Each is `a:lnTlToBr` or `a:lnBlToTr` as a left-to-right table draws it, or that mirrored.
  const back = probe.rtl === true && rules.lead === 'rowStart';
  const upwards = rules.rising !== 'downwards';
  const all = [
    { pen: penOf(down, rules), ends: ends([left, top], [right, bottom], back), side: 1 as const },
    {
      pen: penOf(up, rules),
      ends: ends([left, bottom], [right, top], upwards === back),
      side: rules.rising === 'mirrored' ? (-1 as const) : (1 as const),
    },
  ];
  return all.flatMap(({ pen, ends: [from, to], side }) =>
    pen === null ? [] : [{ pen, from, to, side, marks: slanted(pen, from, to, side, rules) }],
  );
}

/** A table's diagonals in the order they are painted, each with what it paints. */
export function diagonalsOf(sketch: Sketch): readonly Slanted[] {
  const on = laid(sketch);
  return on.grid.anchors.flatMap((cell) => diagonalsAt(on, cell, WINNERS));
}

/** The figures one stroke is: a rail at a time within a dash, a dash at a time along the line. */
function figures(on: Laid, stroke: Stroke, rules: Rules): Mark[] {
  const { axis, at, pen } = stroke;
  const { ink, w, line } = pen;
  const middle = (axis === 'h' ? on.ys : on.xs)[at] ?? NaN;
  const lastEdge = at === (axis === 'h' ? on.ys : on.xs).length - 1;
  const flips = ((): boolean => {
    switch (rules.compound) {
      case 'right':
        return true;
      case 'topLeft':
        return axis === 'v';
      case 'outside': {
        const outer = axis === 'v' && on.probe.rtl === true ? at === 0 : lastEdge;
        return axis === 'h' ? outer : !outer;
      }
      default:
        return false;
    }
  })();
  // The right of travel is below a line drawn rightwards and left of one drawn down, and the first
  // rail is on the left.
  const right = axis === 'h' ? 1 : -1;
  const rails =
    rules.compound === 'single'
      ? [{ offset: 0, width: w }]
      : compoundRails(line.cmpd, w, 'ctr').map((r) => (flips ? { ...r, offset: -r.offset } : r));
  const along = (a: number, b: number, c: number, d: number): Point[] =>
    axis === 'h' ? boxOf(a, c, b, d) : boxOf(c, a, d, b);
  // The export lays a ramp over the whole stroke and shows it through its dashes.
  if (isRamped(ink)) {
    const turned = rules.way === 'line' && axis === 'v';
    return [
      {
        ink: turned ? (ink === RAMP ? RAMP_DOWN : RAMP) : ink,
        corners: along(stroke.from, stroke.to, middle - w / 2, middle + w / 2),
      },
    ];
  }
  const cut = headCut(pen, rules);
  const head = headPen(pen, rules);
  return [
    ...dashesOf(
      {
        pen,
        from: stroke.from + cut.head,
        to: stroke.to - cut.tail,
        phase: stroke.phase + (rules.extras === 'dashedFromStart' ? 0 : cut.head),
      },
      rules,
    ).flatMap((dash) =>
      inkedOf(dash, rails, pen, rules).map(([from, to, near, far]): Mark => ({
        ink,
        corners: along(from, to, middle + right * near, middle + right * far),
      })),
    ),
    ...headsOf(pen, rules).map(({ atStart }): Mark => {
      const tip = atStart ? stroke.from : stroke.to;
      const back = tip + (atStart ? 1 : -1) * HEAD_LENGTH * head;
      const half = (HEAD_WIDTH * head) / 2;
      const point = (u: number, v: number): Point => (axis === 'h' ? [u, v] : [v, u]);
      return {
        ink,
        corners: [point(tip, middle), point(back, middle - half), point(back, middle + half)],
      };
    }),
  ];
}

/** How far an inset pen lies from its line, on the right of travel. */
export const insetOf = (pen: Pen, rules: Rules): number => {
  if (pen.line.algn !== 'in' || rules.extras === 'ignored') return 0;
  return rules.extras === 'insetLeft' ? -pen.w / 2 : pen.w / 2;
};

/**
 * The pen an inset one is the right side of, which its dashes and its caps are counted in; any
 * other's own.
 */
const linePen = ({ w, line }: Pen, rules: Rules): number =>
  line.algn !== 'in' || ['own', 'headsOnly'].includes(rules.inset) ? w : 2 * w;
/** The same for its heads. */
const headPen = (pen: Pen, rules: Rules): number =>
  linePen(pen, rules.inset === 'headsOnly' ? { ...rules, inset: 'doubled' } : rules);

/**
 * What a round cap is half a disc over: how far right of its line its middle is, and how wide it
 * is.
 */
export function coverOf(pen: Pen, rules: Rules): StrokeRail {
  const own = { offset: insetOf(pen, rules), width: pen.w };
  const alone = pen.line.cmpd === 'sng' && rules.inset !== 'wholeRounds';
  if (alone || rules.inset === 'bandRounds' || linePen(pen, rules) === pen.w) return own;
  return { offset: 0, width: linePen(pen, rules) };
}

/** How far a cap takes a dash past its end. */
export function capOf(pen: Pen, rules: Rules): number {
  if (pen.line.cap === 'flat' || rules.cap === 'nothing') return 0;
  return (pen.line.cap === 'rnd' ? coverOf(pen, rules).width : linePen(pen, rules)) / 2;
}

/**
 * A medium triangle, in pen widths: its length and width, and how far short of its tip the line
 * stops (C4).
 */
const HEAD_LENGTH = 3;
const HEAD_WIDTH = 3;
const HEAD_CUT = 2.5;

function headsOf({ line }: Pen, rules: Rules): { readonly atStart: boolean }[] {
  if (rules.extras === 'ignored') return [];
  const drawn = (end: ResolvedLine['headEnd']): boolean => end !== null && end.type !== 'none';
  return [
    ...(drawn(line.headEnd) ? [{ atStart: true }] : []),
    ...(drawn(line.tailEnd) ? [{ atStart: false }] : []),
  ];
}

function headCut(pen: Pen, rules: Rules): { readonly head: number; readonly tail: number } {
  const heads = rules.extras === 'fullLength' ? [] : headsOf(pen, rules);
  const cut = (atStart: boolean): number =>
    heads.some((head) => head.atStart === atStart) ? HEAD_CUT * headPen(pen, rules) : 0;
  return { head: cut(true), tail: cut(false) };
}

/**
 * What one dash inks, from and to along the line and across it to its right: its rails, and a round
 * cap over them all.
 */
function inkedOf(
  [from, to]: Point,
  rails: readonly StrokeRail[],
  pen: Pen,
  rules: Rules,
): readonly (readonly [from: number, to: number, near: number, far: number])[] {
  const whole = rules.cap === 'wholePen' && pen.line.cap === 'rnd' && rails.length > 1;
  const inset = insetOf(pen, rules);
  const cover = coverOf(pen, rules);
  const [start, stop] = whole ? [from + cover.width / 2, to - cover.width / 2] : [from, to];
  const over = (a: number, b: number, { offset, width }: StrokeRail) =>
    [a, b, offset - width / 2, offset + width / 2] as const;
  return [
    ...rails.map((rail) => over(start, stop, { ...rail, offset: inset + rail.offset })),
    ...(whole ? [over(from, start, cover), over(stop, to, cover)] : []),
  ];
}

/** A length's noise, in points: what is left of a line is a sum. */
const NOISE = 1e-6;

/** The stretches of a stroke its dash inks, with what its cap adds before and after them. */
export function dashesOf(
  { pen, from, to, phase }: Omit<Stroke, 'axis' | 'at'>,
  rules: Rules,
  [before, after]: Point = [capOf(pen, rules), capOf(pen, rules)],
): readonly Point[] {
  const { dash, cap } = pen.line;
  if (dash === null || dash.length === 0) return [[from - before, to + after]];
  /** Shortened by the cap that ends each dash, which then paints the length the file names. */
  const rounded = cap === 'rnd' && (rules.cap === 'wholePen' || rules.cap === 'railByRail');
  const shortened = rules.cap === 'everyDash' || rounded;
  const lengths = dashArray(dash, linePen(pen, rules), shortened ? cap : 'flat');
  const within = rules.cap === 'onDash' ? 0 : after;
  const out: Point[] = [];
  let at = phase;
  for (let k = 0; at < to; k = (k + 1) % lengths.length) {
    const end = at + (lengths[k] ?? 0);
    if (k % 2 === 0 && end >= from) {
      const [a, b] = [Math.max(at, from), Math.min(end, to)];
      if (shortened || rules.cap === 'grownDash') out.push([a - before, b + after]);
      else out.push([a === from ? a - before : a, to - b <= within + NOISE ? b + after : b]);
    }
    at = end;
  }
  return out;
}

export const boxOf = (left: number, top: number, right: number, bottom: number): Point[] => [
  [left, top],
  [right, top],
  [right, bottom],
  [left, bottom],
];

/* -------------------------------------------------------------------------- */
/* the drawing                                                                */
/* -------------------------------------------------------------------------- */

const isRamp = (markup: string): boolean => markup.startsWith('<a:gradFill');
const inkOf = (markup: string): string | null => {
  if (isRamp(markup)) return RAMP;
  return /^<a:solidFill><a:srgbClr val="(\w{6})"/.exec(markup)?.[1] ?? null;
};

/** Which of two cells' texts is painted first, under each reading of `texts`. */
const IN_ORDER: {
  readonly [R in Rules['texts']]: (a: GridCell, b: GridCell, rtl: boolean) => number;
} = {
  lastColumnFirst: (a, b) => a.row - b.row || b.col - a.col,
  rightFirst: (a, b, rtl) => a.row - b.row || (rtl ? a.col - b.col : b.col - a.col),
  asWritten: (a, b) => a.row - b.row || a.col - b.col,
  byColumns: (a, b) => a.col - b.col || a.row - b.row,
  backwards: (a, b) => b.row - a.row || b.col - a.col,
};

/** The table as `rules` would paint it, everything in the order it is painted. */
export function predict(probe: Probe, rules: Rules): Painted[] {
  const on = laid(probe);
  const { grid, xs, ys } = on;
  const span = (row: number, col: number, rows: number, cols: number): Point[] => {
    const [a, b] = [xs[col] ?? NaN, xs[col + cols] ?? NaN];
    return boxOf(Math.min(a, b), ys[row] ?? NaN, Math.max(a, b), ys[row + rows] ?? NaN);
  };
  const whole = span(0, 0, grid.rows, grid.cols);

  const background: Mark[] = ((): Mark[] => {
    const ink = inkOf(probe.tblPr ?? '');
    return ink === null ? [] : [{ ink, corners: whole }];
  })();
  const fillOf = ({ row, col, rows, cols }: GridCell): Mark[] => {
    const ink = inkOf(probe.fill?.(row, col) ?? '');
    if (ink === null) return [];
    if (!isRamped(ink) || rules.box === 'own')
      return [{ ink, corners: span(row, col, rows, cols) }];
    if (rules.box === 'table') return [{ ink, corners: whole }];
    return Array.from({ length: rows * cols }, (_, i) => ({
      ink,
      corners: span(row + Math.floor(i / cols), col + (i % cols), 1, 1),
    }));
  };
  const slants = (cell: GridCell): readonly Mark[] =>
    diagonalsAt(on, cell, rules).flatMap(({ marks }) => marks);

  const strokes = (axis: 'h' | 'v', at: number): Mark[] => {
    const marks = strokesOn(on, axis, at, rules).flatMap((stroke) => figures(on, stroke, rules));
    if (rules.box !== 'table') return marks;
    return marks.map((mark) => (isRamped(mark.ink) ? { ...mark, corners: whole } : mark));
  };
  const inner = (axis: 'h' | 'v'): Mark[] =>
    Array.from({ length: (axis === 'h' ? grid.rows : grid.cols) - 1 }, (_, i) =>
      strokes(axis, i + 1),
    ).flat();
  const down = (): Mark[] => inner('v');
  const across = (): Mark[] => inner('h');
  const outline = (): Mark[] => [
    ...strokes('v', 0),
    ...strokes('v', grid.cols),
    ...strokes('h', 0),
    ...strokes('h', grid.rows),
  ];
  const each = <T>(of: (cell: GridCell) => readonly T[]): T[] => grid.anchors.flatMap(of);
  const fills = each(fillOf);
  const diagonals = each(slants);
  const textOf = ({ row, col }: GridCell): Painted[] => {
    const text = textAt(probe, row, col);
    return text === undefined ? [] : [{ text }];
  };
  const inOrder = IN_ORDER[rules.texts];
  const texts = grid.anchors.toSorted((a, b) => inOrder(a, b, probe.rtl === true)).flatMap(textOf);

  /** The borders of one colour, and those with a ramp, about the diagonals. */
  const inPasses = (lines: readonly Mark[]): readonly Mark[] => {
    if (rules.ramps === 'inPlace') return [...lines, ...diagonals];
    const [plain, ramps] = [true, false].map((one) =>
      lines.filter(({ ink }) => isRamped(ink) !== one),
    ) as [Mark[], Mark[]];
    return rules.ramps === 'last'
      ? [...plain, ...diagonals, ...ramps]
      : [...plain, ...ramps, ...diagonals];
  };

  const painted = ((): Painted[] => {
    switch (rules.order) {
      case 'acrossLast':
        return [...fills, ...inPasses([...down(), ...across(), ...outline()]), ...texts];
      case 'downLast':
        return [...fills, ...across(), ...down(), ...outline(), ...diagonals, ...texts];
      case 'outlineFirst':
        return [...fills, ...outline(), ...down(), ...across(), ...diagonals, ...texts];
      case 'diagonalsFirst':
        return [...fills, ...diagonals, ...down(), ...across(), ...outline(), ...texts];
      case 'textFirst':
        return [...fills, ...texts, ...down(), ...across(), ...outline(), ...diagonals];
      case 'cellByCell':
        return each((cell) => [
          ...fillOf(cell),
          ...strokes('v', cell.col),
          ...strokes('h', cell.row),
          ...slants(cell),
          ...textOf(cell),
        ]);
    }
  })();
  const all = [...background, ...painted];
  if (!(probe.tblPr ?? '').includes('<a:effectLst>')) return all;
  const shadowed = ((): readonly Painted[] => {
    switch (rules.effects) {
      case 'paint':
        return all.filter((one) => 'corners' in one);
      case 'text':
        return all;
      case 'fills':
        return [...background, ...fills];
      case 'background':
        return [{ ink: SHADOW, corners: whole }];
    }
  })();
  return [
    ...shadowed.map((one): Painted =>
      'text' in one
        ? one
        : {
            ink: SHADOW,
            corners: one.corners.map(([x, y]) => [x + SHADOW_OFFSET, y + SHADOW_OFFSET] as const),
          },
    ),
    ...all,
  ];
}

const ends = (from: Point, to: Point, swapped: boolean): [Point, Point] =>
  swapped ? [to, from] : [from, to];

/**
 * A diagonal's figures: the first rail on the left of travel, or on its right where `side` is -1.
 */
function slanted(pen: Pen, from: Point, to: Point, side: 1 | -1, rules: Rules): Mark[] {
  const { line, w, ink } = pen;
  const length = Math.hypot(to[0] - from[0], to[1] - from[1]);
  const [ux, uy] = [(to[0] - from[0]) / length, (to[1] - from[1]) / length];
  const at = (along: number, across: number): Point => [
    from[0] + ux * along - side * uy * across,
    from[1] + uy * along + side * ux * across,
  ];
  const cut = headCut(pen, rules);
  const head = headPen(pen, rules);
  if (isRamped(ink)) {
    const xs = [at(0, -w / 2), at(0, w / 2), at(length, -w / 2), at(length, w / 2)].map(([x]) => x);
    const ys = [at(0, -w / 2), at(0, w / 2), at(length, -w / 2), at(length, w / 2)].map(
      ([, y]) => y,
    );
    return [
      { ink, corners: boxOf(Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)) },
    ];
  }
  return [
    ...dashesOf({ pen, from: cut.head, to: length - cut.tail, phase: cut.head }, rules).flatMap(
      (dash) =>
        inkedOf(dash, compoundRails(line.cmpd, w, 'ctr'), pen, rules).map(
          ([start, stop, near, far]): Mark => ({
            ink,
            corners: [at(start, near), at(stop, near), at(stop, far), at(start, far)],
          }),
        ),
    ),
    ...headsOf(pen, rules).map(({ atStart }): Mark => {
      const tip = atStart ? 0 : length;
      const back = tip + (atStart ? 1 : -1) * HEAD_LENGTH * head;
      const half = (HEAD_WIDTH * head) / 2;
      return { ink, corners: [at(tip, 0), at(back, -half), at(back, half)] };
    }),
  ];
}

/* -------------------------------------------------------------------------- */
/* comparing                                                                  */
/* -------------------------------------------------------------------------- */

/** How far two corners may sit apart and be one, in points: the export draws on a 0.12 pt grid. */
const WITHIN = 0.13;
/**
 * A ramp's strips reach a unit further where a clip cuts them, so theirs is two units and the
 * rounding.
 */
const RAMP_WITHIN = 0.25;

const oneCorner = (a: Point, b: Point, within: number): boolean =>
  Math.abs(a[0] - b[0]) <= within && Math.abs(a[1] - b[1]) <= within;

function oneMark(a: Painted, b: Painted): boolean {
  if ('text' in a || 'text' in b) return 'text' in a && 'text' in b && a.text === b.text;
  const within = isRamped(a.ink) ? RAMP_WITHIN : WITHIN;
  return (
    a.ink === b.ink &&
    a.corners.every((corner) => b.corners.some((c) => oneCorner(corner, c, within))) &&
    b.corners.every((corner) => a.corners.some((c) => oneCorner(corner, c, within)))
  );
}

/** Whether two tables are painted alike: the same figures and texts, in the same order. */
export const agrees = (a: readonly Painted[], b: readonly Painted[]): boolean =>
  a.length === b.length && a.every((mark, i) => oneMark(mark, b[i] as Painted));
