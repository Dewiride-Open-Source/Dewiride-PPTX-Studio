/**
 * A table on its grid: how wide its columns are, how tall its rows, and where each cell's text goes.
 *
 * Every rule here is C10's (`corpus/ground-truth/table-layout.json`); ADR 0070.
 */

import {
  tableGrid,
  tableStyleOf,
  tableTextLayer,
  type GridCell,
  type Shape,
  type Sheet,
  type Table,
  type TableCell,
  type TableGrid,
  type TableStyle,
  type TextBody,
} from '@pptx-studio/model';
import type { ColorContext } from '@pptx-studio/paint';
import { storedScale } from '@pptx-studio/text';

import type { TextEngine } from '../text/draw.js';
import {
  anchorText,
  textRoom,
  type TextBlock,
  type TextExtent,
  type TextRoom,
} from '../text/layout.js';
import { setText, type SetText } from '../text/lines.js';
import { resolveSource, type ResolvedFrame } from '../text/resolve.js';
import { EMU_PER_POINT, type Box, type Frame, type Vec } from '../transform.js';

/** A cell as drawn: its anchor's grid position and span, its box and its text. */
export interface PlacedCell extends GridCell {
  /** Its whole span, in EMU from the table's top-left corner. */
  readonly box: Box;
  /** In points from the box's top-left corner; `null` in a table laid out without text. */
  readonly text: TextBlock | null;
}

export interface PlacedTable {
  readonly table: Table;
  /** `null` is PowerPoint's default grid. */
  readonly style: TableStyle | null;
  readonly grid: TableGrid;
  /**
   * Every column boundary in EMU from the table's left, from the right in a right-to-left table.
   */
  readonly xs: readonly number[];
  /** Every row boundary, in EMU from the table's top. */
  readonly ys: readonly number[];
  /** In the order of `grid.anchors`. */
  readonly cells: readonly PlacedCell[];
}

/**
 * What a cell's text reads besides the table: whose shape it is, on which sheet, in which colours.
 */
export interface TableSurroundings {
  readonly shape: Shape;
  readonly sheet: Sheet;
  readonly colors: ColorContext;
}

/** A cell's side margins, and its top and bottom ones, where `a:tcPr` states none, in EMU (C7). */
const DEFAULT_SIDE = 91440;
const DEFAULT_END = 45720;

/** What every column keeps beside the side margins that fall in it, in EMU. */
const COLUMN_FLOOR = 2 * EMU_PER_POINT;

const UNSCALED = storedScale();

type Insets = ResolvedFrame['insets'];

function marginsOf(cell: TableCell | null): Insets {
  const props = cell?.props;
  return {
    left: props?.marL ?? DEFAULT_SIDE,
    top: props?.marT ?? DEFAULT_END,
    right: props?.marR ?? DEFAULT_SIDE,
    bottom: props?.marB ?? DEFAULT_END,
  };
}

/* -------------------------------------------------------------------------- */
/* the grid                                                                   */
/* -------------------------------------------------------------------------- */

/** Each column as drawn: never narrower than the margins of the cells that start or end in it. */
function columnWidths(grid: TableGrid): readonly number[] {
  const widths = [...grid.widths];
  for (const { col, cols, cell } of grid.anchors) {
    const { left, right } = marginsOf(cell);
    const last = col + cols - 1;
    for (let at = col; at <= last; at++) {
      const least = COLUMN_FLOOR + (at === col ? left : 0) + (at === last ? right : 0);
      widths[at] = Math.max(widths[at]!, least);
    }
  }
  return widths;
}

/** Where each of a run of sizes ends, from zero. */
function boundaries(sizes: readonly number[]): readonly number[] {
  const at = [0];
  for (const size of sizes) at.push(at.at(-1)! + size);
  return at;
}

/**
 * Where each row as drawn ends, from zero: it is `@h` tall, or what the cells that end in it need
 * beyond the rows before it.
 */
function rowBoundaries(grid: TableGrid, needOf: (anchor: GridCell) => number): readonly number[] {
  const ending: GridCell[][] = grid.heights.map(() => []);
  for (const anchor of grid.anchors) ending[anchor.row + anchor.rows - 1]?.push(anchor);
  const at = [0];
  grid.heights.forEach((least, row) => {
    let end = at[row]! + least;
    for (const anchor of ending[row]!) end = Math.max(end, at[anchor.row]! + needOf(anchor));
    at.push(end);
  });
  return at;
}

/* -------------------------------------------------------------------------- */
/* a cell's text                                                              */
/* -------------------------------------------------------------------------- */

/** The empty paragraph a cell has where the file gives it no text body, or no `a:tc` at all. */
function emptyBody(node: TextBody['node']): TextBody {
  return {
    bodyPr: undefined,
    lstStyle: undefined,
    paragraphs: [{ props: undefined, level: 0, content: [], endParaRPr: undefined, node }],
    node,
  };
}

/** A cell's frame is its `a:tcPr` alone: PowerPoint reads nothing of its body's `a:bodyPr`. */
function frameOfCell(cell: TableCell | null): ResolvedFrame {
  const { left, top, right, bottom } = marginsOf(cell);
  return {
    anchor: cell?.props?.anchor ?? 't',
    anchorCtr: cell?.props?.anchorCtr ?? false,
    vertical: cell?.props?.vert ?? 'horz',
    wrap: 'square',
    insets: {
      left: left / EMU_PER_POINT,
      top: top / EMU_PER_POINT,
      right: right / EMU_PER_POINT,
      bottom: bottom / EMU_PER_POINT,
    },
    columns: 1,
    columnSpacing: 0,
    rtlColumns: false,
    bodyRotation: 0,
    upright: false,
    vertOverflow: 'overflow',
    lnSpcReduction: UNSCALED.lnSpcReduction,
    spcFirstLastPara: false,
  };
}

/** A cell's extent, which no turn or mirror of its table's frame reaches. */
const extentOf = (cx: number, cy: number): TextExtent => ({
  widthPt: cx / EMU_PER_POINT,
  heightPt: cy / EMU_PER_POINT,
  rot: 0,
  flipH: false,
  flipV: false,
});

/** A cell's text: what it asks of its rows in EMU, and its block once they have given it a box. */
interface CellText {
  readonly need: number;
  readonly blockIn: (box: Box) => TextBlock;
}

function setCell(
  { cell, row, col }: GridCell,
  cx: number,
  { table, style, grid }: Pick<PlacedTable, 'table' | 'style' | 'grid'>,
  { shape, sheet, colors }: TableSurroundings,
  engine: TextEngine,
): CellText {
  const written = cell?.text;
  const body =
    written === undefined || written.paragraphs.length === 0 ? emptyBody(table.node) : written;
  const layer = tableTextLayer(table, style, grid, row, col);
  const text = resolveSource({
    body,
    context: {
      sheet,
      shape,
      defaultTextStyle: engine.defaultTextStyle,
      cell: { lstStyle: body.lstStyle, layer },
    },
    colors,
    frame: frameOfCell(cell),
    fontScale: UNSCALED.fontScale,
  });
  const { frame } = text;
  const setIn = ({ columnPt }: TextRoom): SetText => setText(text, columnPt.widthPt, engine);
  // Level lines need no row to be set, and turned ones ask nothing of theirs.
  const level = frame.vertical === 'horz' ? setIn(textRoom(frame, extentOf(cx, 0))) : null;
  const { top, bottom } = frame.insets;
  return {
    need: level === null ? 0 : (level.heightPt + top + bottom) * EMU_PER_POINT,
    blockIn: (box) => {
      const room = textRoom(frame, extentOf(box.cx, box.cy));
      return anchorText(text, level ?? setIn(room), room);
    },
  };
}

/* -------------------------------------------------------------------------- */
/* the table                                                                  */
/* -------------------------------------------------------------------------- */

/**
 * Lay a table out. Without an engine its cells have no text, and its rows the height the file
 * gives.
 */
export function layoutTable(
  table: Table,
  around: TableSurroundings,
  engine: TextEngine | null,
): PlacedTable {
  const grid = tableGrid(table);
  const style = tableStyleOf(table, around.sheet.tableStyles);
  const fromLeft = boundaries(columnWidths(grid));
  const width = fromLeft.at(-1)!;
  const xs = table.props?.rtl === true ? fromLeft.map((x) => width - x) : fromLeft;

  const texts = new Map<GridCell, CellText>();
  if (engine !== null) {
    for (const anchor of grid.anchors) {
      const cx = fromLeft[anchor.col + anchor.cols]! - fromLeft[anchor.col]!;
      texts.set(anchor, setCell(anchor, cx, { table, style, grid }, around, engine));
    }
  }
  const ys = rowBoundaries(grid, (anchor) => texts.get(anchor)?.need ?? 0);

  return {
    table,
    style,
    grid,
    xs,
    ys,
    cells: grid.anchors.map((anchor) => {
      const [start, end] = [xs[anchor.col]!, xs[anchor.col + anchor.cols]!];
      const [top, bottom] = [ys[anchor.row]!, ys[anchor.row + anchor.rows]!];
      const box = { x: Math.min(start, end), y: top, cx: Math.abs(end - start), cy: bottom - top };
      return { ...anchor, box, text: texts.get(anchor)?.blockIn(box) ?? null };
    }),
  };
}

/**
 * Where a table is drawn: at its grid's size, from the corner its reading starts at, never turned.
 */
export function tableFrame({ table, xs, ys }: PlacedTable, written: Frame): Frame {
  const cx = Math.abs(xs.at(-1)! - xs[0]!);
  return {
    x: table.props?.rtl === true ? written.x + written.cx - cx : written.x,
    y: written.y,
    cx,
    cy: ys.at(-1)!,
    rot: 0,
    flipH: false,
    flipV: false,
  };
}

/** The cell of a table under a point, both in the table's own space; `null` off its grid. */
export function tableCellAt({ cells }: PlacedTable, { x, y }: Vec): PlacedCell | null {
  const within = ({ box }: PlacedCell): boolean =>
    x >= box.x && x < box.x + box.cx && y >= box.y && y < box.y + box.cy;
  return cells.find(within) ?? null;
}
