/**
 * The readings C10's probes are scored against: each rule, its rivals, and the table either draws.
 *
 * Lengths are points on the slide.
 */

import { placeChild, type Frame } from '../../../../../packages/render-svg/dist/index.js';
import {
  baselineDrop,
  CENTRED_SPLIT,
  centredDrop,
  lastLineHeight,
  lineAdvance,
  wrapText,
  type BaselineSplit,
} from '../../../../../packages/text/dist/index.js';
import {
  anchorOf,
  EMU_PER_POINT,
  frameAsWritten,
  sum,
  type Cell,
  type Para,
  type Probe,
  type Question,
  type Space,
  type Transform,
} from './probes.ts';

/**
 * What PowerPoint advances a 12-point Courier New character by, in ems (T1), and the face's box.
 */
const ADVANCE = 7.25 / 12;
const COURIER_NEW: BaselineSplit = { ascent: 1705 / 2048, descent: 615 / 2048 };
/** `a:tcPr`'s default margins, in points: 91440 and 45720 EMU. */
const DEFAULT_MARGINS = { l: 7.2, t: 3.6, r: 7.2, b: 3.6 };
/** What every column keeps beyond the side margins that fall in it, in points. */
const COLUMN_FLOOR = 2;

/* -------------------------------------------------------------------------- */
/* the readings                                                               */
/* -------------------------------------------------------------------------- */

/** One answer to each question. `RIVALS` lists every other answer worth ruling out. */
export interface Rules {
  /** What a row must hold: its cells' text and margins, the text alone, or nothing beyond `@h`. */
  readonly grow: 'content' | 'text' | 'written';
  /** The last line's height: trimmed as a shape's text is (T4), or its whole advance. */
  readonly lastLine: 'trimmed' | 'whole';
  /** The first paragraph's space before and the last one's space after. */
  readonly edges: 'dropped' | 'before' | 'after' | 'both';
  /** Which rows take what a spanning cell needs beyond the rows it spans. */
  readonly excess: 'last' | 'first' | 'even' | 'share' | 'none';
  /** When: as each row closes, or after every row, in the anchors' order. */
  readonly order: 'rows' | 'anchors';
  /** What a spanning cell's side margins make its columns hold. */
  readonly floor: 'sides' | 'visualSides' | 'bareMiddle' | 'last' | 'first' | 'even' | 'none';
  readonly body: 'ignored' | 'honoured';
  /** What `anchor="just"` and `"dist"` do. */
  readonly anchor: 'bottom' | 'top' | 'centre';
  readonly anchorCtr: 'honoured' | 'ignored';
  /** Whether turned text makes its row as tall as its longest unbroken line. */
  readonly vertical: 'free' | 'grows';
  /** Which side of a right-to-left table's cell `marL` is. */
  readonly margins: 'physical' | 'logical';
  readonly align: 'physical' | 'table' | 'paragraph';
  readonly frame: 'ignored' | 'applied';
  /**
   * Which side of the frame as written a right-to-left table keeps when its width is not the
   * frame's.
   */
  readonly edge: 'right' | 'left';
  /** Where a table in a group goes, and at which size. */
  readonly group: 'corner' | 'centre' | 'scaled';
  readonly longWord: 'characters' | 'overflow' | 'asWritten';
  /**
   * What a cell with no text body, or no `a:tc` at all, asks of its row: an empty line, its
   * margins, or nothing.
   */
  readonly bare: 'line' | 'margins' | 'nothing';
}

export const WINNERS: Rules = {
  grow: 'content',
  lastLine: 'trimmed',
  edges: 'dropped',
  excess: 'last',
  order: 'rows',
  floor: 'sides',
  body: 'ignored',
  anchor: 'bottom',
  anchorCtr: 'honoured',
  vertical: 'free',
  margins: 'physical',
  align: 'physical',
  frame: 'ignored',
  edge: 'right',
  group: 'corner',
  longWord: 'characters',
  bare: 'line',
};

export const RIVALS: { readonly [Q in Question]: readonly Rules[Q][] } = {
  grow: ['text', 'written'],
  lastLine: ['whole'],
  edges: ['before', 'after', 'both'],
  excess: ['first', 'even', 'share', 'none'],
  order: ['anchors'],
  floor: ['visualSides', 'bareMiddle', 'last', 'first', 'even', 'none'],
  body: ['honoured'],
  anchor: ['top', 'centre'],
  anchorCtr: ['ignored'],
  vertical: ['grows'],
  margins: ['logical'],
  align: ['table', 'paragraph'],
  frame: ['applied'],
  edge: ['left'],
  group: ['centre', 'scaled'],
  longWord: ['overflow', 'asWritten'],
  bare: ['margins', 'nothing'],
};

/** One drawn line: its text, where its baseline starts on the slide, and its turn in degrees. */
export interface DrawnLine {
  readonly text: string;
  readonly x: number;
  readonly y: number;
  readonly turn: number;
}

export interface DrawnCell {
  readonly row: number;
  readonly col: number;
  /** The painted box on the slide: left, top, right, bottom. */
  readonly box: readonly [number, number, number, number];
}

export interface Drawing {
  readonly cells: readonly DrawnCell[];
  readonly lines: readonly DrawnLine[];
}

/* -------------------------------------------------------------------------- */
/* a cell's text                                                              */
/* -------------------------------------------------------------------------- */

interface SetLine {
  readonly text: string;
  readonly top: number;
  readonly height: number;
  readonly size: number;
  readonly width: number;
  readonly align: 'l' | 'ctr' | 'r';
}

interface SetBlock {
  readonly lines: readonly SetLine[];
  readonly height: number;
}

/** A paragraph with no run and no `a:endParaRPr` is set at the built-in 18 points. */
const DEFAULT_SIZE = 18;

const widthOf = (text: string, sz: number): number => text.length * ADVANCE * sz;

function spacePoints(space: Space | undefined, sz: number): number {
  if (space === undefined) return 0;
  return 'pct' in space
    ? lineAdvance(sz * 100, { kind: 'percent', value: space.pct * 1000 })
    : space.pts;
}

/**
 * One stretch between breaks, broken as a shape's text is; a word too long goes as the rule says.
 */
function broken(text: string, sz: number, width: number, byCharacter: boolean): readonly string[] {
  if (text === '') return [''];
  const measure = (from: number, to: number): number => widthOf(text.slice(from, to), sz);
  if (byCharacter) {
    const boxes = wrapText({
      text,
      widthPt: Math.max(width, 0.01),
      measure,
      measureHyphen: () => 0,
    });
    return boxes.map((box) => text.slice(box.start, box.end).trimEnd());
  }
  const out: string[] = [];
  for (const word of text.split(' ')) {
    const last = out.at(-1);
    if (last !== undefined && widthOf(`${last} ${word}`, sz) <= width)
      out[out.length - 1] = `${last} ${word}`;
    else out.push(word);
  }
  return out;
}

function setBlock(
  paras: readonly Para[],
  width: number,
  rules: Rules,
  rtlTable: boolean,
  overflows: boolean,
  scale = 1,
): SetBlock {
  const lines: SetLine[] = [];
  let at = 0;
  /** What the last line's height exceeds its share of the block by. */
  let spare = 0;
  const byCharacter =
    rules.longWord === 'characters' || (rules.longWord === 'asWritten' && !overflows);
  paras.forEach((para, i) => {
    const sz = (para.sz ?? 12) * scale;
    const first = i === 0;
    const last = i === paras.length - 1;
    if (!first || rules.edges === 'before' || rules.edges === 'both')
      at += spacePoints(para.before, sz);
    const mirrored =
      rules.align === 'table' ? rtlTable : rules.align === 'paragraph' && para.rtl === true;
    const written = para.align ?? 'l';
    const align = !mirrored || written === 'ctr' ? written : written === 'l' ? 'r' : 'l';
    for (const stretch of para.text.split('\n')) {
      for (const text of broken(stretch, sz, width, byCharacter)) {
        const size = para.text === '' ? (para.end ?? DEFAULT_SIZE) * scale : sz;
        const line = para.line;
        const height = lineAdvance(
          size * 100,
          line === undefined
            ? undefined
            : 'pct' in line
              ? { kind: 'percent', value: line.pct * 1000 }
              : { kind: 'points', value: line.pts * 100 },
        );
        lines.push({ text, top: at, height, size, width: widthOf(text, sz), align });
        at += height;
        spare = height - lastLineHeight(height, size, COURIER_NEW);
      }
    }
    if (!last || rules.edges === 'after' || rules.edges === 'both')
      at += spacePoints(para.after, sz);
  });
  return { lines, height: rules.lastLine === 'whole' ? at : at - spare };
}

/* -------------------------------------------------------------------------- */
/* the layout                                                                 */
/* -------------------------------------------------------------------------- */

interface Laid {
  readonly row: number;
  readonly col: number;
  readonly over: readonly [number, number];
  readonly cell: Cell;
  readonly margins: { l: number; t: number; r: number; b: number };
}

/** What the honoured `a:bodyPr` of the rival reading would make of the cell. */
function honoured(cell: Cell): Pick<Cell, 'margins' | 'anchor' | 'vert' | 'anchorCtr'> & {
  wrap: boolean;
  scale: number;
  columns: number;
} {
  const a = cell.body?.attrs ?? {};
  const inset = (name: string, own: number | undefined): number | undefined =>
    a[name] === undefined ? own : Number(a[name]) / EMU_PER_POINT;
  const margins = {
    l: inset('lIns', cell.margins?.l),
    t: inset('tIns', cell.margins?.t),
    r: inset('rIns', cell.margins?.r),
    b: inset('bIns', cell.margins?.b),
  };
  return {
    margins: Object.fromEntries(Object.entries(margins).filter(([, v]) => v !== undefined)),
    ...(a['anchor'] === undefined ? {} : { anchor: a['anchor'] as Cell['anchor'] }),
    ...(a['vert'] === undefined ? {} : { vert: a['vert'] }),
    ...(a['anchorCtr'] === undefined ? {} : { anchorCtr: true }),
    wrap: a['wrap'] !== 'none',
    scale: cell.body?.inner?.includes('fontScale') === true ? 0.5 : 1,
    columns: Number(a['numCol'] ?? 1),
  } as ReturnType<typeof honoured>;
}

function laidCells(probe: Probe, rules: Rules): readonly Laid[] {
  const out: Laid[] = [];
  probe.rows.forEach((_, row) => {
    probe.cols.forEach((__, col) => {
      const covering = anchorOf(probe, row, col);
      if (covering !== null && (covering[0] !== row || covering[1] !== col)) return;
      const written = probe.cells[`${String(row)},${String(col)}`] ?? {
        paras: [{ text: '', end: 6 }],
      };
      const cell: Cell =
        rules.body === 'honoured' && written.body !== undefined
          ? { ...written, ...(honoured(written) as Partial<Cell>) }
          : written.without === undefined
            ? written
            : { ...written, paras: [{ text: '' }] };
      const margins = { ...DEFAULT_MARGINS, ...cell.margins };
      const swap = rules.margins === 'logical' && probe.rtl === true;
      out.push({
        row,
        col,
        over: cell.span ?? [1, 1],
        cell,
        margins: swap ? { ...margins, l: margins.r, r: margins.l } : margins,
      });
    });
  });
  return out;
}

const isTurned = (cell: Cell): boolean => cell.vert !== undefined && cell.vert !== 'horz';

function columnsOf(probe: Probe, cells: readonly Laid[], rules: Rules): number[] {
  const cols = [...probe.cols];
  const hold = (col: number, width: number): void => {
    cols[col] = Math.max(cols[col] ?? 0, width);
  };
  for (const { col, over, margins } of cells) {
    const total = margins.l + margins.r + COLUMN_FLOOR;
    const last = col + over[1] - 1;
    if (over[1] === 1) hold(col, total);
    else if (['sides', 'visualSides', 'bareMiddle'].includes(rules.floor)) {
      const swap = probe.rtl === true && rules.floor === 'visualSides';
      hold(swap ? last : col, margins.l + COLUMN_FLOOR);
      hold(swap ? col : last, margins.r + COLUMN_FLOOR);
      if (rules.floor !== 'bareMiddle') {
        for (let c = col + 1; c < last; c++) hold(c, COLUMN_FLOOR);
      }
    } else if (rules.floor === 'even') {
      for (let c = col; c <= last; c++) hold(c, total / over[1]);
    } else if (rules.floor !== 'none') {
      const short = total - sum(cols.slice(col, last + 1));
      const taker = rules.floor === 'last' ? last : col;
      if (short > 0) cols[taker] = (cols[taker] ?? 0) + short;
    }
  }
  return cols;
}

/** The height a cell asks of its rows, or `null` where its text runs up or down. */
function heightNeeded(laid: Laid, width: number, rules: Rules, rtl: boolean): number | null {
  const { cell, margins } = laid;
  if (isTurned(cell) && rules.vertical === 'free') return null;
  if (cell.without !== undefined && rules.bare !== 'line') {
    return rules.bare === 'margins' ? margins.t + margins.b : 0;
  }
  if (isTurned(cell)) {
    const longest = Math.max(
      ...(cell.paras ?? []).map((para) => widthOf(para.text, para.sz ?? 12)),
    );
    return longest + margins.t + margins.b;
  }
  const block = setBlock(
    cell.paras ?? [],
    width - margins.l - margins.r,
    rules,
    rtl,
    cell.horzOverflow === 'overflow',
    scaleOf(cell, rules),
  );
  if (rules.grow === 'written') return 0;
  return block.height + (rules.grow === 'text' ? 0 : margins.t + margins.b);
}

const scaleOf = (cell: Cell, rules: Rules): number =>
  rules.body === 'honoured' ? honoured(cell).scale : 1;

function rowsOf(
  probe: Probe,
  cells: readonly Laid[],
  cols: readonly number[],
  rules: Rules,
): number[] {
  const rows = [...probe.rows];
  const need = (laid: Laid): number =>
    heightNeeded(
      laid,
      sum(cols.slice(laid.col, laid.col + laid.over[1])),
      rules,
      probe.rtl === true,
    ) ?? 0;
  const settle = (laid: Laid): void => {
    const from = laid.row;
    const to = laid.row + laid.over[0];
    const spanned = rows.slice(from, to);
    const excess = need(laid) - sum(spanned);
    if (excess <= 0 || rules.excess === 'none') return;
    spanned.forEach((height, i) => {
      const part =
        rules.excess === 'even'
          ? 1 / spanned.length
          : rules.excess === 'share'
            ? sum(spanned) === 0
              ? 1 / spanned.length
              : height / sum(spanned)
            : i === (rules.excess === 'last' ? spanned.length - 1 : 0)
              ? 1
              : 0;
      rows[from + i] = height + excess * part;
    });
  };
  const own = (row: number): void => {
    for (const laid of cells) {
      if (laid.row === row && laid.over[0] === 1) rows[row] = Math.max(rows[row] ?? 0, need(laid));
    }
  };
  if (rules.order === 'rows') {
    rows.forEach((_, row) => {
      own(row);
      for (const laid of cells) {
        if (laid.over[0] > 1 && laid.row + laid.over[0] - 1 === row) settle(laid);
      }
    });
  } else {
    rows.forEach((_, row) => {
      own(row);
    });
    for (const laid of cells) if (laid.over[0] > 1) settle(laid);
  }
  return rows;
}

function linesOf(laid: Laid, box: DrawnCell['box'], rules: Rules, rtl: boolean): DrawnLine[] {
  const { cell, margins } = laid;
  const left = box[0] + margins.l;
  const right = box[2] - margins.r;
  const top = box[1] + margins.t;
  const bottom = box[3] - margins.b;
  const vert = isTurned(cell) ? (cell.vert ?? 'horz') : 'horz';
  const swap = vert !== 'horz';
  const along = swap ? bottom - top : right - left;
  const across = swap ? right - left : bottom - top;
  const own = rules.body === 'honoured' ? honoured(cell) : null;
  const width = own?.wrap === false ? 1e6 : along / (own?.columns ?? 1);
  const block = setBlock(
    cell.paras ?? [],
    width,
    rules,
    rtl,
    cell.horzOverflow === 'overflow',
    scaleOf(cell, rules),
  );
  const anchor = cell.anchor ?? 't';
  const placed =
    anchor === 'just' || anchor === 'dist'
      ? { bottom: 'b', top: 't', centre: 'ctr' }[rules.anchor]
      : anchor;
  const offset =
    placed === 'b' ? across - block.height : placed === 'ctr' ? (across - block.height) / 2 : 0;
  const widest = Math.max(0, ...block.lines.map((line) => line.width));
  const centred =
    cell.anchorCtr === true && rules.anchorCtr === 'honoured' ? (along - widest) / 2 : 0;
  return block.lines
    .filter((line) => line.text !== '')
    .map((line) => {
      const room = cell.anchorCtr === true && rules.anchorCtr === 'honoured' ? widest : along;
      const start =
        centred +
        (line.align === 'r'
          ? room - line.width
          : line.align === 'ctr'
            ? (room - line.width) / 2
            : 0);
      const stacked = vert === 'eaVert' || vert === 'mongolianVert';
      const drop = stacked
        ? baselineDrop(line.height, line.size, CENTRED_SPLIT) + centredDrop(line.size, COURIER_NEW)
        : baselineDrop(line.height, line.size, COURIER_NEW);
      const base = offset + line.top + drop;
      switch (vert) {
        case 'horz':
          return { text: line.text, x: left + start, y: top + base, turn: 0 };
        case 'vert270':
          return { text: line.text, x: left + base, y: bottom - start, turn: 270 };
        case 'mongolianVert':
          // Its lines stack from the other side, so each one's own top still faces right.
          return {
            text: line.text,
            x:
              left +
              offset +
              line.top +
              2 * baselineDrop(line.height, line.size, CENTRED_SPLIT) -
              drop,
            y: top + start,
            turn: 90,
          };
        default:
          return { text: line.text, x: right - base, y: top + start, turn: 90 };
      }
    });
}

/* -------------------------------------------------------------------------- */
/* the frame                                                                  */
/* -------------------------------------------------------------------------- */

const boxOf = (t: Transform): Frame => ({
  x: t.off[0],
  y: t.off[1],
  cx: t.ext[0],
  cy: t.ext[1],
  rot: t.rot ?? 0,
  flipH: t.flipH === true,
  flipV: t.flipV === true,
});

/** The rectangle a shape with this transform would have on the slide, groups composed. */
function placedFrame(probe: Probe): Frame {
  let frame: Frame = { x: 0, y: 0, cx: 0, cy: 0, rot: 0, flipH: false, flipV: false };
  let space = { sx: 1, sy: 1, ox: 0, oy: 0 };
  for (const g of probe.groups ?? []) {
    frame = placeChild(frame, space, boxOf(g));
    space = {
      sx: frame.cx / g.chExt[0],
      sy: frame.cy / g.chExt[1],
      ox: g.chOff[0],
      oy: g.chOff[1],
    };
  }
  return placeChild(frame, space, boxOf(frameAsWritten(probe)));
}

/** A point turned and mirrored about a centre, as an ordinary shape's would be. */
function through(frame: Frame, x: number, y: number): readonly [number, number] {
  const cx = frame.x + frame.cx / 2;
  const cy = frame.y + frame.cy / 2;
  const dx = (x - cx) * (frame.flipH ? -1 : 1);
  const dy = (y - cy) * (frame.flipV ? -1 : 1);
  const angle = (frame.rot * Math.PI) / 180;
  return [
    cx + dx * Math.cos(angle) - dy * Math.sin(angle),
    cy + dx * Math.sin(angle) + dy * Math.cos(angle),
  ];
}

/** The table as `rules` would draw it: every painted cell and every line of text. */
export function predict(probe: Probe, rules: Rules): Drawing {
  const cells = laidCells(probe, rules);
  const cols = columnsOf(probe, cells, rules);
  const rows = rowsOf(probe, cells, cols, rules);
  const width = sum(cols);
  const height = sum(rows);
  const frame = placedFrame(probe);
  const grouped = (probe.groups ?? []).length > 0;
  const centred = grouped && rules.group === 'centre';
  const fromRight = probe.rtl === true && rules.edge === 'right';
  const left = centred
    ? frame.x + (frame.cx - width) / 2
    : fromRight
      ? frame.x + frame.cx - width
      : frame.x;
  const top = centred ? frame.y + (frame.cy - height) / 2 : frame.y;
  const scaled = grouped && rules.group === 'scaled';
  const sx = scaled ? frame.cx / width : 1;
  const sy = scaled ? frame.cy / height : 1;
  const turn = rules.frame === 'applied' || scaled ? frame : null;
  const put = (x: number, y: number): readonly [number, number] => {
    const at: readonly [number, number] = [left + (x - left) * sx, top + (y - top) * sy];
    return turn === null ? at : through(turn, at[0], at[1]);
  };
  const drawnCells: DrawnCell[] = [];
  const lines: DrawnLine[] = [];
  for (const laid of cells) {
    const start = sum(cols.slice(0, laid.col));
    const end = start + sum(cols.slice(laid.col, laid.col + laid.over[1]));
    const from = sum(rows.slice(0, laid.row));
    const to = from + sum(rows.slice(laid.row, laid.row + laid.over[0]));
    const box: DrawnCell['box'] = [
      left + (probe.rtl === true ? width - end : start),
      top + from,
      left + (probe.rtl === true ? width - start : end),
      top + to,
    ];
    // A position nobody wrote a cell for has no fill to show where it is.
    if (laid.cell.without === 'cell') continue;
    const corners = [
      put(box[0], box[1]),
      put(box[2], box[1]),
      put(box[2], box[3]),
      put(box[0], box[3]),
    ];
    const xs = corners.map((c) => c[0]);
    const ys = corners.map((c) => c[1]);
    drawnCells.push({
      row: laid.row,
      col: laid.col,
      box: [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)],
    });
    for (const line of linesOf(laid, box, rules, probe.rtl === true)) {
      const [x, y] = put(line.x, line.y);
      lines.push({ text: line.text, x, y, turn: (line.turn + (turn?.rot ?? 0)) % 360 });
    }
  }
  return { cells: drawnCells, lines };
}

/* -------------------------------------------------------------------------- */
/* comparing                                                                  */
/* -------------------------------------------------------------------------- */

/**
 * How far two positions may sit apart and be one, in points: the export's text is on a 0.12 pt
 * grid.
 */
const WITHIN = 0.13;

const near = (a: number, b: number): boolean => Math.abs(a - b) <= WITHIN;
const allNear = (a: readonly number[], b: readonly number[]): boolean =>
  a.length === b.length && a.every((value, i) => near(value, b[i] ?? NaN));

/** Whether two drawings are one: every painted box and every line where the other has it. */
export function agrees(a: Drawing, b: Drawing): boolean {
  return (
    a.cells.length === b.cells.length &&
    a.cells.every((cell, i) => allNear(cell.box, b.cells[i]?.box ?? [])) &&
    a.lines.length === b.lines.length &&
    a.lines.every((line, i) => {
      const other = b.lines[i];
      return (
        other !== undefined &&
        line.text === other.text &&
        line.turn === other.turn &&
        near(line.x, other.x) &&
        near(line.y, other.y)
      );
    })
  );
}
