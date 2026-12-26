/**
 * A table's lines: which stretch of a grid line one stroke covers, and where a cell's diagonals run.
 *
 * Every rule here is C11's (`corpus/ground-truth/table-borders/lines.json`); ADR 0070.
 */

import {
  tableCellDiagonals,
  tableEdgeLine,
  themedLine,
  type Theme,
  type Themeable,
} from '@pptx-studio/model';
import {
  resolveLine,
  type ColorContext,
  type Line,
  type ResolvedLine,
  type Rgba,
} from '@pptx-studio/paint';

import type { Vec } from '../transform.js';

import type { PlacedTable } from './layout.js';

/** A line's pen, and the colour `phClr` takes in it. */
export interface TablePen {
  readonly line: ResolvedLine;
  readonly phClr: Rgba | null;
}

/** One straight stretch of a pen, in EMU from the table's top-left corner. */
export interface PenRun {
  readonly pen: TablePen;
  readonly from: Vec;
  readonly to: Vec;
  /** Which side of travel a compound pen's first rail is on: 1 for the left, -1 for the right. */
  readonly side: 1 | -1;
}

/** What a table's references resolve against. */
export interface TableTheme {
  readonly theme: Theme | null;
  readonly colors: ColorContext;
}

type Axis = 'h' | 'v';

/**
 * A pen on one grid edge, with what the file wrote for it: neighbours written alike are one stroke.
 */
interface EdgePen extends TablePen {
  readonly written: string;
}

/**
 * Every edge's pen, by the grid line it lies on and its place along it; `null` where none is drawn.
 */
type GridPens = Readonly<Record<Axis, readonly (readonly (EdgePen | null)[])[]>>;

function penOf(stated: Themeable<Line>, { theme, colors }: TableTheme): EdgePen | null {
  const { line: written, phClr } = themedLine(stated, theme, colors);
  if (written === null) return null;
  const line = resolveLine(written);
  if (line.fill.type === 'none' || line.width < 0) return null;
  // Only a line of one colour is drawn where it has no width (C12, `brush`).
  if (line.fill.type !== 'solid' && line.width === 0) return null;
  return { line, phClr, written: JSON.stringify([written, phClr]) };
}

function gridPens({ table, style, grid }: PlacedTable, theme: TableTheme): GridPens {
  const penAt = (axis: Axis, at: number, k: number): EdgePen | null => {
    const edge = axis === 'h' ? { axis, row: at, col: k } : { axis, row: k, col: at };
    const stated = tableEdgeLine(table, style, grid, edge);
    return stated === null ? null : penOf(stated.value, theme);
  };
  const lines = (axis: Axis, last: number, along: number): (EdgePen | null)[][] =>
    Array.from({ length: last + 1 }, (_, at) =>
      Array.from({ length: along }, (__, k) => penAt(axis, at, k)),
    );
  return { h: lines('h', grid.rows, grid.cols), v: lines('v', grid.cols, grid.rows) };
}

/** The strokes of one grid line: `bounds` along it, `middle` across it. */
function runsOn(
  pens: GridPens,
  axis: Axis,
  at: number,
  bounds: readonly number[],
  middle: number,
): readonly PenRun[] {
  const line = pens[axis][at]!;
  const crossing = pens[axis === 'h' ? 'v' : 'h'];
  const step = bounds.at(-1)! < bounds[0]! ? -1 : 1;
  /**
   * How far a pen passes grid point `k`: half the widest line crossing there in whole EMU (C12,
   * `brush`), where it is the wider.
   */
  const past = (pen: EdgePen, next: EdgePen | null, k: number): number => {
    const width = pen.line.width;
    // A hairline runs from grid point to grid point, whatever crosses it.
    if (width === 0) return 0;
    const widths = [at - 1, at].map((beside) => crossing[k]?.[beside]?.line.width ?? 0);
    const reach = Math.floor(Math.max(...widths) / 2);
    return next === null ? reach : Math.sign(width - next.line.width) * reach;
  };
  const point = (along: number): Vec =>
    axis === 'h' ? { x: along, y: middle } : { x: middle, y: along };

  const out: PenRun[] = [];
  let first = 0;
  while (first < line.length) {
    const pen = line[first] ?? null;
    let end = first + 1;
    while (end < line.length && line[end]?.written === pen?.written) end += 1;
    if (pen !== null) {
      const start = bounds[first]! - step * past(pen, line[first - 1] ?? null, first);
      const stop = bounds[end]! + step * past(pen, line[end] ?? null, end);
      // Left to right or top to bottom, in a right-to-left table too.
      const [from, to] = [Math.min(start, stop), Math.max(start, stop)];
      out.push({ pen, from: point(from), to: point(to), side: 1 });
    }
    first = end;
  }
  return out;
}

/**
 * A table's borders in the order they are painted: the inner verticals by column, the inner
 * horizontals by row, then the two sides, the top and the bottom.
 */
export function tableBorders(placed: PlacedTable, theme: TableTheme): readonly PenRun[] {
  const { grid, xs, ys } = placed;
  const pens = gridPens(placed, theme);
  const inner = (axis: Axis, last: number): [Axis, number][] =>
    Array.from({ length: last - 1 }, (_, i) => [axis, i + 1]);
  const lines: readonly [Axis, number][] = [
    ...inner('v', grid.cols),
    ...inner('h', grid.rows),
    ['v', 0],
    ['v', grid.cols],
    ['h', 0],
    ['h', grid.rows],
  ];
  return lines.flatMap(([axis, at]) =>
    axis === 'h' ? runsOn(pens, axis, at, xs, ys[at]!) : runsOn(pens, axis, at, ys, xs[at]!),
  );
}

/**
 * Each cell's diagonals over its whole span, the falling one first, from the side its row starts
 * at. A rising one is a falling one mirrored, so its first rail is on the other side of travel.
 */
export function tableDiagonals(placed: PlacedTable, theme: TableTheme): readonly PenRun[] {
  const { table, grid, cells } = placed;
  const back = table.props?.rtl === true;
  return cells.flatMap(({ row, col, box }) => {
    const { down, up } = tableCellDiagonals(table, grid, row, col);
    const [left, right] = [box.x, box.x + box.cx];
    const [top, bottom] = [box.y, box.y + box.cy];
    const run = (line: Line | null, start: Vec, end: Vec, side: 1 | -1): readonly PenRun[] => {
      const pen = line === null ? null : penOf({ kind: 'value', value: line }, theme);
      if (pen === null) return [];
      return [{ pen, from: back ? end : start, to: back ? start : end, side }];
    };
    return [
      ...run(down, { x: left, y: top }, { x: right, y: bottom }, 1),
      ...run(up, { x: left, y: bottom }, { x: right, y: top }, -1),
    ];
  });
}
