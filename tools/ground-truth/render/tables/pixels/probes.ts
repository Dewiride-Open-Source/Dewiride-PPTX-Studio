/**
 * Experiment C12 - what a pixel shows of a table: its thin borders, their ends and heads, its
 * diagonals, its gradients and patterns, and its fills.
 *
 * Twelve tables to a slide, exported at five widths. `models.ts` draws a probe under each reading,
 * and `analyse.ts` scores them on every pixel.
 */

import {
  EMU_PER_POINT,
  frameXml,
  pen,
  solid,
  uniform,
  type Pen,
  type Sketch,
} from '../borders/probes.ts';

/** A deck of tables, named for the question it was drawn to answer. */
export type Deck =
  | 'pen'
  | 'kinds'
  | 'inset'
  | 'ends'
  | 'heads'
  | 'least'
  | 'place'
  | 'corner'
  | 'slant'
  | 'brush'
  | 'fillEdge'
  | 'fillCorner'
  | 'pattern';
/** The last four have no deck of their own: the diagonals and the inset pens answer them. */
export type Question = Deck | 'hair' | 'square' | 'rounds' | 'brushInset';
/** The decks whose tables answer each question. */
export const ASKED_OF: { readonly [Q in Question]: readonly Deck[] } = {
  pen: ['pen'],
  kinds: ['kinds', 'heads'],
  inset: ['inset'],
  rounds: ['inset'],
  brushInset: ['inset'],
  ends: ['ends'],
  heads: ['heads', 'least'],
  least: ['least', 'heads'],
  place: ['place'],
  corner: ['corner', 'slant'],
  slant: ['slant'],
  hair: ['slant'],
  square: ['slant'],
  brush: ['brush'],
  fillEdge: ['fillEdge'],
  fillCorner: ['fillCorner'],
  pattern: ['pattern'],
};
/** Left, top, right, bottom, in points on the slide. */
export type Box = readonly [number, number, number, number];

/** Something with a pattern, as it lies before it is turned and mirrored about its middle. */
export interface Hatched {
  readonly prst: string;
  readonly box: Box;
  /** The table or the group it is in; its own box where it is in neither. */
  readonly within: Box;
  readonly degrees: number;
  readonly flipH: boolean;
  readonly flipV: boolean;
}

export interface Probe {
  readonly id: string;
  readonly asks: Deck;
  /** Its slide in the deck of its question. */
  readonly slide: number;
  readonly table: Sketch | null;
  readonly xml: (id: number) => string;
  readonly hatched: readonly Hatched[];
}

/** The export widths in pixels, over a slide of 960 points. */
export const EXPORT_WIDTHS = [960, 1280, 1920, 2560, 3840] as const;
export const SLIDE_WIDTH = 960;
/** The width at which a pattern's pixel is one of the export's: 96 to the inch. */
export const PATTERN_WIDTH = 1280;

/* -------------------------------------------------------------------------- */
/* where a table lies                                                         */
/* -------------------------------------------------------------------------- */

interface Grid extends Pick<Sketch, 'cols' | 'rows'> {
  readonly corner: { readonly x: number; readonly y: number };
}

/** Off whole points, so every edge falls somewhere else within its pixel. */
const OFF_GRID: Grid = {
  corner: { x: 20.1, y: 14.2 },
  cols: [60.3, 61.7, 59.9],
  rows: [38.3, 39.7],
};
/** Half way between two pixels, where one rule rounds up and another down. */
const HALF_GRID: Grid = {
  corner: { x: 20.5, y: 14.5 },
  cols: [60, 61, 60.5],
  rows: [38, 39],
};
/** Taller than wide, where a diagonal is steep. */
const TALL_GRID: Grid = {
  corner: { x: 20.1, y: 14.2 },
  cols: [30.3, 31.7, 29.9],
  rows: [50.3, 51.7],
};
/** As tall as wide, where a diagonal is neither. */
const EVEN_GRID: Grid = {
  corner: { x: 20.1, y: 14.2 },
  cols: [40.3, 40.3, 40.3],
  rows: [40.3, 40.3],
};
/**
 * Whole points, `start` of one and `past` EMU more: at 960 pixels every edge of a border two points
 * wide is that far past a sample, and from half a point every edge of a fill that far past a centre.
 */
const rung = (past: number, start = 0): Grid => ({
  corner: { x: 20 + start + past / EMU_PER_POINT, y: 14 + start + past / EMU_PER_POINT },
  cols: [60, 61, 60],
  rows: [38, 39],
});
/** Whole pixels at `PATTERN_WIDTH`, and no two boundaries a tile of eight apart. */
const PATTERN_GRID: Grid = {
  corner: { x: 20.25, y: 14.25 },
  cols: [57, 61.5, 62.25],
  rows: [36, 39.75, 38.25],
};
/**
 * As small as an empty cell is, for the fewest dashes, along which PowerPoint's rounding adds up; and
 * no dash of a pen a pixel wide starts or stops near a line's end.
 */
const SMALL_GRID: Grid = {
  corner: { x: 20.1, y: 14.2 },
  cols: [17.3, 18.7, 16.9],
  rows: [15.3, 15.9],
};
/** From one table to the next: whole points, and whole pixels at `PATTERN_WIDTH`. */
const SLOT = { across: 309, down: 129 };
const SLOTS_ACROSS = 3;
const SLOTS = 12;

/** A probe that takes whichever slot is next. */
type Waiting = (corner: { readonly x: number; readonly y: number }) => {
  readonly id: string;
  readonly table?: Sketch;
  readonly xml: (id: number) => string;
  readonly hatched?: readonly Hatched[];
};

const tabled =
  (grid: Grid, id: string, more: Omit<Sketch, 'id' | 'origin' | 'cols' | 'rows'>): Waiting =>
  ({ x, y }) => {
    const origin = { x: x + grid.corner.x, y: y + grid.corner.y };
    const table: Sketch = { id, origin, cols: grid.cols, rows: grid.rows, ...more };
    return { id, table, xml: (n) => frameXml(table, n), hatched: hatchedCells(table) };
  };
const lined = (id: string, one: Pen, grid = OFF_GRID): Waiting => tabled(grid, id, uniform(one));
/** One level border and one upright one, whose ends are a cell apart. */
const parted = (id: string, one: Pen, grid = OFF_GRID): Waiting =>
  tabled(grid, id, {
    h: (row) => (row === 1 ? one : null),
    v: (_, col) => (col === 1 ? one : null),
  });
/** A falling diagonal and a rising one, in cells apart. */
const crossed = (id: string, one: Pen, grid = OFF_GRID): Waiting =>
  tabled(grid, id, { tlToBr: { '0,0': one }, blToTr: { '1,2': one } });

/* -------------------------------------------------------------------------- */
/* fills                                                                      */
/* -------------------------------------------------------------------------- */

const BLACK = '000000';
const WHITE = 'FFFFFF';
/** A gradient of one colour throughout, so only the way it is painted differs from a plain pen. */
const ramp = (hex: string): string =>
  `<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="${hex}"/></a:gs><a:gs pos="100000"><a:srgbClr val="${hex}"/></a:gs></a:gsLst><a:lin ang="0" scaled="0"/></a:gradFill>`;
const HALF_CLEAR =
  '<a:solidFill><a:srgbClr val="000000"><a:alpha val="50000"/></a:srgbClr></a:solidFill>';
const pattern = (prst: string, front = BLACK, back = WHITE): string =>
  `<a:pattFill prst="${prst}"><a:fgClr><a:srgbClr val="${front}"/></a:fgClr><a:bgClr><a:srgbClr val="${back}"/></a:bgClr></a:pattFill>`;
/** A pattern of one colour throughout, for the same. */
const plainPattern = (hex: string): string => pattern('pct50', hex, hex);

type PenLook = Parameters<typeof pen>[2];
const ramped = (w: number, more: PenLook = {}): Pen => pen(w, ramp(BLACK), more);
const hatched = (w: number, more: PenLook = {}): Pen => pen(w, plainPattern(BLACK), more);
const inset = (w: number, more: PenLook = {}, ink = BLACK): Pen =>
  pen(w, ink, { algn: 'in', ...more });
/** A pen with everything PowerPoint's own dialogs write of one that has nothing. */
const inFull = (w: number): Pen =>
  pen(w, BLACK, {
    cap: 'flat',
    cmpd: 'sng',
    algn: 'ctr',
    dash: 'solid',
    end: '<a:round/><a:headEnd type="none" w="med" len="med"/><a:tailEnd type="none" w="med" len="med"/>',
  });
const headEnd = (type: string, size: string): string =>
  `<a:headEnd type="${type}" w="${size}" len="${size}"/>`;
const headed = (type: string, size = 'med'): PenLook => ({
  end: `${headEnd(type, size)}<a:tailEnd type="${type}" w="${size}" len="${size}"/>`,
});
const patternOf = (markup: string): string | null => /prst="(\w+)"/.exec(markup)?.[1] ?? null;
const chequered =
  (dark: 0 | 1) =>
  (row: number, col: number): string =>
    solid((row + col) % 2 === dark ? BLACK : 'FFFFFF');

const along = (sizes: readonly number[], from: number): number[] =>
  sizes.reduce<number[]>((all, size) => [...all, (all.at(-1) ?? 0) + size], [from]);

/** The cells of a table with a pattern, or the table where its background has one. */
function hatchedCells(table: Sketch): Hatched[] {
  const { x, y } = table.origin ?? { x: 0, y: 0 };
  const widths = table.rtl === true ? table.cols.toReversed() : table.cols;
  const [xs, ys] = [along(widths, x), along(table.rows, y)];
  const within: Box = [x, y, xs.at(-1) ?? x, ys.at(-1) ?? y];
  const still = { within, degrees: 0, flipH: false, flipV: false };
  const behind = patternOf(table.tblPr ?? '');
  if (behind !== null) return [{ prst: behind, box: within, ...still }];
  const count = table.cols.length;
  return table.rows.flatMap((_, row) =>
    table.cols.flatMap((_, col) => {
      const at = table.rtl === true ? count - 1 - col : col;
      const prst = patternOf(table.fill?.(row, at) ?? '');
      const box: Box = [xs[col] ?? 0, ys[row] ?? 0, xs[col + 1] ?? 0, ys[row + 1] ?? 0];
      return prst === null ? [] : [{ prst, box, ...still }];
    }),
  );
}

/* -------------------------------------------------------------------------- */
/* ordinary shapes, which a pattern fills in the same way                     */
/* -------------------------------------------------------------------------- */

const emu = (points: number): string => String(Math.round(points * EMU_PER_POINT));
const xfrm = (
  [l, t, r, b]: Box,
  { degrees = 0, flipH = false, flipV = false }: Partial<Hatched>,
  child = '',
): string =>
  `<a:xfrm${degrees === 0 ? '' : ` rot="${String(degrees * 60000)}"`}${flipH ? ' flipH="1"' : ''}${flipV ? ' flipV="1"' : ''}>` +
  `<a:off x="${emu(l)}" y="${emu(t)}"/><a:ext cx="${emu(r - l)}" cy="${emu(b - t)}"/>${child}</a:xfrm>`;
const shapeXml = (id: number, box: Box, fill: string, turned: Partial<Hatched> = {}): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${String(id)}" name="shape ${String(id)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr>${xfrm(box, turned)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fill}<a:ln><a:noFill/></a:ln></p:spPr></p:sp>`;

const SHAPE = { width: 90, height: 60 };
const shaped =
  (id: string, prst: string, turned: Partial<Hatched> = {}): Waiting =>
  ({ x, y }) => {
    const [l, t] = [x + 44.25, y + 36.75];
    const box: Box = [l, t, l + SHAPE.width, t + SHAPE.height];
    return {
      id,
      xml: (n) => shapeXml(n, box, pattern(prst), turned),
      hatched: [{ prst, box, within: box, degrees: 0, flipH: false, flipV: false, ...turned }],
    };
  };

/** Two shapes at half their drawn size in a group with a pattern: one takes it, one has its own. */
const grouped =
  (id: string, prst: string): Waiting =>
  ({ x, y }) => {
    const [l, t] = [x + 24.75, y + 30.75];
    const within: Box = [l, t, l + 240, t + SHAPE.height];
    const still = { prst, within, degrees: 0, flipH: false, flipV: false };
    const child = `<a:chOff x="0" y="0"/><a:chExt cx="${emu(120)}" cy="${emu(30)}"/>`;
    return {
      id,
      xml: (n) =>
        `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${String(n)}" name="${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
        `<p:grpSpPr>${xfrm(within, {}, child)}${pattern(prst)}</p:grpSpPr>` +
        shapeXml(n + 100, [0, 0, 45, 30], '<a:grpFill/>') +
        shapeXml(n + 200, [73.5, 0, 118.5, 30], pattern(prst)) +
        '</p:grpSp>',
      hatched: [
        { ...still, box: [l, t, l + 90, t + 60] },
        { ...still, box: [l + 147, t, l + 237, t + 60] },
      ],
    };
  };

type Point = readonly [x: number, y: number];
/** A place on a table's grid. */
type GridPoint = readonly [col: number, row: number];

/** How wide a line with a pattern is, in points: sixteen pixels at `PATTERN_WIDTH`. */
const BAND = 12;

/** What a line covers: a box round its middle, turned to go its way. */
function bandOf([ax, ay]: Point, [bx, by]: Point): Omit<Hatched, 'prst'> {
  const [cx, cy, half] = [(ax + bx) / 2, (ay + by) / 2, Math.hypot(bx - ax, by - ay) / 2];
  const box: Box = [cx - half, cy - BAND / 2, cx + half, cy + BAND / 2];
  const degrees = (Math.atan2(by - ay, bx - ax) * 180) / Math.PI;
  return { box, within: box, degrees, flipH: false, flipV: false };
}

/** A table with one line, which has a pattern. */
const lineHatched =
  (
    id: string,
    prst: string,
    drawn: (one: Pen) => Pick<Sketch, 'h' | 'v' | 'tlToBr'>,
    from: GridPoint,
    to: GridPoint,
  ): Waiting =>
  ({ x, y }) => {
    const { corner, cols, rows } = PATTERN_GRID;
    const origin = { x: x + corner.x, y: y + corner.y };
    const [xs, ys] = [along(cols, origin.x), along(rows, origin.y)];
    const at = ([col, row]: GridPoint): Point => [xs[col] ?? NaN, ys[row] ?? NaN];
    const table: Sketch = { id, origin, cols, rows, ...drawn(pen(BAND, pattern(prst))) };
    const hatched = [{ prst, ...bandOf(at(from), at(to)) }];
    return { id, table, xml: (n) => frameXml(table, n), hatched };
  };

/* -------------------------------------------------------------------------- */
/* the probes                                                                 */
/* -------------------------------------------------------------------------- */

const PLAIN_WIDTHS = [
  ...[0, 0.25, 0.5, 0.6, 0.7, 0.75, 0.8, 0.9, 1, 1.1, 1.25, 1.4, 1.45, 1.5, 1.55, 1.6],
  ...[1.7, 1.8, 1.9, 1.95, 2, 2.05, 2.25],
];
/** Two tiles that repeat nowhere within themselves, and one drawn in greys. */
const TILES = ['shingle', 'divot', 'dnDiag'] as const;
const tileOf = (col: number): string => pattern(TILES[col % TILES.length] ?? TILES[0]);

/**
 * Borders by their widths in points: up to the widest with a dash or a head that is still a pixel wide,
 * and one an EMU wider.
 */
const LEAST = [
  ...[0, 0.05, 0.1].map((w) => [String(w), w] as const),
  ...[1677, 1678].map((width) => [`${String(width)}-emu`, width / EMU_PER_POINT] as const),
];

/**
 * How far past a whole point each table of the ladder is, in EMU, slot by slot: 1/512 of a pixel is
 * 24.8 at 960 pixels and 6.2 at 3840, and where each lies no width has it within noise of that.
 */
const RUNGS = [5, 14, 0, 7, 23, 16, 8, 27, 28, 4, 21, 60];
/**
 * The part of a point and the EMU each filled table of the ladder is past a whole point: 1/32 of a
 * pixel is 396.9 EMU past a centre at 960 pixels, 198.4 at 1920, 99.2 at 3840 and 297.7 at 1280.
 */
const FILL_RUNGS = [
  ...[0, 60, 380, 393, 401, 420].map((past) => [0.5, past] as const),
  ...[194, 203].map((past) => [0.25, past] as const),
  ...[95, 104, 290, 305].map((past) => [0.125, past] as const),
];

const WAITING: { readonly [D in Deck]: readonly Waiting[] } = {
  pen: PLAIN_WIDTHS.map((w) => lined(`t-${String(w)}`, pen(w, BLACK))),
  kinds: [
    ...[0.5, 1, 1.5].map((w) => lined(`k-dash-${String(w)}`, pen(w, BLACK, { dash: 'dash' }))),
    lined('k-dot-0.75', pen(0.75, BLACK, { dash: 'sysDot' })),
    ...[0.75, 1.5, 3].map((w) => lined(`k-dbl-${String(w)}`, pen(w, BLACK, { cmpd: 'dbl' }))),
    lined('k-tri-3', pen(3, BLACK, { cmpd: 'tri' })),
    ...[0.75, 1.5].flatMap((w) => [
      lined(`k-clear-${String(w)}`, pen(w, HALF_CLEAR)),
      lined(`k-ramp-${String(w)}`, ramped(w)),
    ]),
    lined('k-dash-0', pen(0, BLACK, { dash: 'dash' })),
    lined('k-dbl-0', pen(0, BLACK, { cmpd: 'dbl' })),
    // Drawn once or twice shows in what it lets through.
    lined('k-clear-dbl-0', pen(0, HALF_CLEAR, { cmpd: 'dbl' })),
    ...[0.75, 1.5, 2.25].map((w) => lined(`k-in-full-${String(w)}`, inFull(w))),
  ],
  inset: [
    ...[0.25, 0.5, 0.6, 0.75, 0.9, 1, 1.5, 3].map((w) => lined(`i-${String(w)}`, inset(w))),
    ...[1, 3].map((w) => lined(`i-dash-${String(w)}`, inset(w, { dash: 'dash' }))),
    lined('i-square-3', inset(3, { cap: 'sq' })),
    lined('i-round-3', inset(3, { cap: 'rnd' })),
    lined('i-round-dbl-6', inset(6, { cap: 'rnd', cmpd: 'dbl' })),
    lined('i-dash-square-3', inset(3, { dash: 'dash', cap: 'sq' })),
    lined('i-dash-round-3', inset(3, { dash: 'dash', cap: 'rnd' })),
    lined('i-dash-round-dbl-6', inset(6, { dash: 'dash', cap: 'rnd', cmpd: 'dbl' })),
    crossed('i-slant-dash-3', inset(3, { dash: 'dash' })),
    crossed('i-slant-square-3', inset(3, { cap: 'sq' })),
    crossed('i-slant-round-3', inset(3, { cap: 'rnd' })),
    crossed('i-slant-round-dbl-6', inset(6, { cap: 'rnd', cmpd: 'dbl' })),
    crossed('i-slant-dash-square-3', inset(3, { dash: 'dash', cap: 'sq' })),
    ...[1, 3].map((w) =>
      lined(`i-brush-dash-${String(w)}`, inset(w, { dash: 'dash' }, ramp(BLACK))),
    ),
    lined('i-brush-square-3', inset(3, { cap: 'sq' }, ramp(BLACK))),
    lined('i-brush-dash-square-3', inset(3, { dash: 'dash', cap: 'sq' }, ramp(BLACK))),
    lined('i-brush-dash-dbl-6', inset(6, { dash: 'dash', cmpd: 'dbl' }, ramp(BLACK))),
    lined('i-brush-hatch-dash-3', inset(3, { dash: 'dash' }, plainPattern(BLACK))),
    crossed('i-brush-slant-dash-3', inset(3, { dash: 'dash' }, ramp(BLACK))),
  ],
  ends: [0.75, 1, 1.5]
    .flatMap((w) => [
      lined(`e-flat-${String(w)}`, pen(w, BLACK, { cap: 'flat' })),
      lined(`e-square-${String(w)}`, pen(w, BLACK, { cap: 'sq' })),
      lined(`e-round-${String(w)}`, pen(w, BLACK, { cap: 'rnd' })),
    ])
    .concat([
      lined('e-square-3', pen(3, BLACK, { cap: 'sq' })),
      lined('e-round-3', pen(3, BLACK, { cap: 'rnd' })),
      lined('e-round-dbl-6', pen(6, BLACK, { cap: 'rnd', cmpd: 'dbl' })),
    ]),
  heads: [
    ...[0.15, 0.25, 0.3, 0.5, 0.75, 1, 1.4, 1.5, 1.6, 2, 2.25, 2.5, 3, 4.5].map((w) =>
      parted(`a-${String(w)}`, pen(w, BLACK, headed('triangle'))),
    ),
    ...['stealth', 'arrow', 'oval', 'diamond'].flatMap((type) => [
      ...[0.15, 0.75].map((w) =>
        parted(`a-${type}-${String(w)}`, pen(w, BLACK, headed(type, 'lg'))),
      ),
      parted(`a-${type}-2.25`, pen(2.25, BLACK, headed(type))),
    ]),
    ...[1, 3].flatMap((w) => [
      parted(`a-dash-${String(w)}`, pen(w, BLACK, { dash: 'dash', ...headed('triangle') })),
      parted(
        `a-square-${String(w)}`,
        pen(w, BLACK, { cap: 'sq', end: headEnd('triangle', 'med') }),
      ),
      parted(
        `a-round-${String(w)}`,
        pen(w, BLACK, { cap: 'rnd', end: headEnd('triangle', 'med') }),
      ),
    ]),
    parted('a-one-0.75', pen(0.75, BLACK, { end: headEnd('triangle', 'med') })),
    ...[0.75, 2.25].map((w) => parted(`a-inset-${String(w)}`, inset(w, headed('triangle')))),
    parted('a-dbl-3', pen(3, BLACK, { cmpd: 'dbl', ...headed('triangle') })),
    parted('a-thick-thin-4.5', pen(4.5, BLACK, { cmpd: 'thickThin', ...headed('triangle') })),
    ...[0.15, 0.75, 1.4, 2.25, 3].map((w) =>
      parted(`a-brush-${String(w)}`, ramped(w, headed('triangle'))),
    ),
    parted('a-brush-arrow-0.75', ramped(0.75, headed('arrow'))),
    ...[0.25, 0.75, 1.4, 2.25, 3].map((w) =>
      crossed(`a-slant-${String(w)}`, pen(w, BLACK, headed('triangle'))),
    ),
    crossed('a-slant-arrow-2.25', pen(2.25, BLACK, headed('arrow'))),
  ],
  least: [
    ...LEAST.flatMap(([name, w]) => [
      parted(`l-dash-${name}`, pen(w, BLACK, { dash: 'lgDash' }), SMALL_GRID),
      parted(`l-${name}`, pen(w, BLACK, headed('triangle', 'lg')), SMALL_GRID),
    ]),
    ...['stealth', 'arrow', 'oval', 'diamond'].map((type) =>
      parted(`l-${type}-0.1`, pen(0.1, BLACK, headed(type, 'lg')), SMALL_GRID),
    ),
    ...[0, 0.1].map((w) =>
      parted(`l-one-${String(w)}`, pen(w, BLACK, { end: headEnd('triangle', 'med') }), SMALL_GRID),
    ),
    ...(['sq', 'rnd'] as const).map((cap) =>
      parted(
        `l-one-${cap}-0.1`,
        pen(0.1, BLACK, { cap, end: headEnd('triangle', 'med') }),
        SMALL_GRID,
      ),
    ),
    parted(
      'l-dash-heads-0.1',
      pen(0.1, BLACK, { dash: 'lgDash', ...headed('triangle') }),
      SMALL_GRID,
    ),
    parted('l-dash-square-0.1', pen(0.1, BLACK, { dash: 'lgDash', cap: 'sq' }), SMALL_GRID),
    parted('l-dash-round-0.1', pen(0.1, BLACK, { dash: 'lgDash', cap: 'rnd' }), SMALL_GRID),
    // PowerPoint paints a block beside a 0.05-point inset pen or a 0.1-point double one with heads.
    ...[0.05, 0.1].map((w) =>
      parted(`l-inset-dash-${String(w)}`, inset(w, { dash: 'lgDash' }), SMALL_GRID),
    ),
    parted('l-inset-0.1', inset(0.1, headed('triangle', 'lg')), SMALL_GRID),
  ],
  place: [
    ...[2.5, 3, 4.5, 6].map((w) => lined(`p-${String(w)}`, pen(w, BLACK))),
    lined('p-tri-6', pen(6, BLACK, { cmpd: 'tri' })),
    lined('p-thick-thin-6', pen(6, BLACK, { cmpd: 'thickThin' })),
    lined('p-dash-3', pen(3, BLACK, { dash: 'dash' })),
    lined('p-clear-3', pen(3, HALF_CLEAR)),
    lined('p-half-3', pen(3, BLACK), HALF_GRID),
    lined('p-dot-2', pen(2, BLACK, { dash: 'sysDot' })),
    lined('p-dash-square-3', pen(3, BLACK, { dash: 'dash', cap: 'sq' })),
    lined('p-dash-round-3', pen(3, BLACK, { dash: 'dash', cap: 'rnd' })),
  ],
  corner: RUNGS.map((past) => tabled(rung(past), `c-line-${String(past)}`, uniform(pen(2, BLACK)))),
  slant: [
    ...[0, 0.5, 1, 1.4, 1.5, 1.6, 2, 3, 4.5].map((w) => crossed(`s-${String(w)}`, pen(w, BLACK))),
    crossed('s-square-1', pen(1, BLACK, { cap: 'sq' })),
    crossed('s-square-2.2', pen(2.2, BLACK, { cap: 'sq' })),
    crossed('s-square-3', pen(3, BLACK, { cap: 'sq' })),
    ...[1, 1.5, 3, 6].map((w) => crossed(`s-dbl-${String(w)}`, pen(w, BLACK, { cmpd: 'dbl' }))),
    crossed('s-thick-thin-6', pen(6, BLACK, { cmpd: 'thickThin' })),
    crossed('s-thin-thick-6', pen(6, BLACK, { cmpd: 'thinThick' })),
    crossed('s-tri-6', pen(6, BLACK, { cmpd: 'tri' })),
    crossed('s-round-1', pen(1, BLACK, { cap: 'rnd' })),
    crossed('s-round-3', pen(3, BLACK, { cap: 'rnd' })),
    crossed('s-round-dbl-6', pen(6, BLACK, { cap: 'rnd', cmpd: 'dbl' })),
    crossed('s-half-1', pen(1, BLACK), HALF_GRID),
    ...[1, 3].flatMap((w) => [
      crossed(`s-tall-${String(w)}`, pen(w, BLACK), TALL_GRID),
      crossed(`s-tall-square-${String(w)}`, pen(w, BLACK, { cap: 'sq' }), TALL_GRID),
      crossed(`s-even-${String(w)}`, pen(w, BLACK), EVEN_GRID),
    ]),
    crossed('s-tall-dbl-3', pen(3, BLACK, { cmpd: 'dbl' }), TALL_GRID),
    ...[1, 3].flatMap((w) => [
      crossed(`s-dash-${String(w)}`, pen(w, BLACK, { dash: 'dash' })),
      crossed(`s-inset-${String(w)}`, inset(w)),
    ]),
    crossed('s-dot-1', pen(1, BLACK, { dash: 'sysDot' })),
    crossed('s-dash-round-3', pen(3, BLACK, { dash: 'dash', cap: 'rnd' })),
    crossed('s-dash-0', pen(0, BLACK, { dash: 'dash' })),
    crossed('s-clear-dbl-0', pen(0, HALF_CLEAR, { cmpd: 'dbl' })),
    crossed('s-inset-0', inset(0)),
    crossed('s-inset-dbl-0', inset(0, { cmpd: 'dbl' })),
  ],
  brush: [
    ...[0.25, 1, 2.25, 3, 4.5].map((w) => lined(`b-${String(w)}`, ramped(w))),
    ...[1, 2].map((w) => lined(`b-half-${String(w)}`, ramped(w), HALF_GRID)),
    lined('b-dash-3', ramped(3, { dash: 'dash' })),
    lined('b-dot-1', ramped(1, { dash: 'sysDot' })),
    lined('b-dbl-6', ramped(6, { cmpd: 'dbl' })),
    lined('b-thick-thin-4.5', ramped(4.5, { cmpd: 'thickThin' })),
    lined('b-square-3', ramped(3, { cap: 'sq' })),
    lined('b-round-3', ramped(3, { cap: 'rnd' })),
    lined('b-round-dbl-6', ramped(6, { cap: 'rnd', cmpd: 'dbl' })),
    lined('b-dash-round-3', ramped(3, { dash: 'dash', cap: 'rnd' })),
    ...[1, 3].map((w) => lined(`b-inset-${String(w)}`, inset(w, {}, ramp(BLACK)))),
    tabled(OFF_GRID, 'b-rows', { h: () => ramped(2), v: () => pen(3, BLACK) }),
    tabled(OFF_GRID, 'b-columns', { h: () => pen(1, BLACK), v: () => ramped(3) }),
    tabled(OFF_GRID, 'b-parted', {
      h: (row, col) => (row === 1 ? (col === 1 ? pen(4, BLACK) : ramped(2.25)) : null),
    }),
    ...[1, 3].map((w) => crossed(`b-slant-${String(w)}`, ramped(w))),
    crossed('b-slant-dbl-6', ramped(6, { cmpd: 'dbl' })),
    crossed('b-slant-square-2.2', ramped(2.2, { cap: 'sq' })),
    lined('b-0', ramped(0)),
    lined('b-dash-0', ramped(0, { dash: 'dash' })),
    crossed('b-slant-0', ramped(0)),
    ...[0, 0.75, 2.25].map((w) => lined(`b-hatch-${String(w)}`, hatched(w))),
    lined('b-hatch-dash-3', hatched(3, { dash: 'dash' })),
    crossed('b-slant-hatch-1', hatched(1)),
    // What is painted last shows where white crosses black.
    tabled(OFF_GRID, 'b-over', {
      h: () => pen(3, ramp(WHITE)),
      v: () => pen(3, BLACK),
      tlToBr: { '0,0': pen(3, BLACK) },
      blToTr: { '1,2': pen(3, ramp(WHITE)) },
    }),
    tabled(OFF_GRID, 'b-over-hatch', {
      h: () => pen(3, BLACK),
      v: () => pen(3, plainPattern(WHITE)),
      tlToBr: { '0,0': pen(3, plainPattern(WHITE)) },
      blToTr: { '0,0': pen(3, BLACK) },
    }),
  ],
  fillEdge: [
    tabled(OFF_GRID, 'f-chequer', { fill: chequered(0) }),
    tabled(OFF_GRID, 'f-chequer-other', { fill: chequered(1) }),
    tabled(HALF_GRID, 'f-half', { fill: chequered(0) }),
    tabled(HALF_GRID, 'f-half-other', { fill: chequered(1) }),
    tabled(OFF_GRID, 'f-background', { tblPr: solid(BLACK) }),
    tabled(HALF_GRID, 'f-background-half', { tblPr: solid(BLACK) }),
  ],
  fillCorner: FILL_RUNGS.map(([start, past]) =>
    tabled(rung(past, start), `c-fill-${String(start)}-${String(past)}`, { fill: chequered(0) }),
  ),
  pattern: [
    tabled(PATTERN_GRID, 'h-cells', { fill: (_, col) => tileOf(col) }),
    tabled(PATTERN_GRID, 'h-merged', {
      spans: { '0,1': [2, 2] },
      fill: (_, col) => tileOf(Math.min(col, 1)),
    }),
    tabled(PATTERN_GRID, 'h-rtl', { rtl: true, fill: (_, col) => tileOf(col) }),
    tabled(PATTERN_GRID, 'h-background', { tblPr: tileOf(0) }),
    shaped('h-shape', 'shingle'),
    shaped('h-shape-soft', 'dnDiag'),
    shaped('h-turned', 'shingle', { degrees: 30 }),
    shaped('h-quarter', 'shingle', { degrees: 90 }),
    shaped('h-mirrored', 'shingle', { flipH: true }),
    shaped('h-upended', 'shingle', { flipV: true }),
    grouped('h-group', 'shingle'),
    lineHatched(
      'h-line-level',
      'shingle',
      (one) => ({ h: (row) => (row === 1 ? one : null) }),
      [0, 1],
      [3, 1],
    ),
    lineHatched(
      'h-line-upright',
      'shingle',
      (one) => ({ v: (_, col) => (col === 1 ? one : null) }),
      [1, 0],
      [1, 3],
    ),
    lineHatched('h-line-slanted', 'shingle', (one) => ({ tlToBr: { '1,1': one } }), [1, 1], [2, 2]),
  ],
};

export const PROBES: readonly Probe[] = (
  Object.entries(WAITING) as [Deck, readonly Waiting[]][]
).flatMap(([asks, all]) =>
  all.map((waiting, k): Probe => {
    const slot = k % SLOTS;
    const {
      table = null,
      hatched = [],
      ...probe
    } = waiting({
      x: SLOT.across * (slot % SLOTS_ACROSS),
      y: SLOT.down * Math.floor(slot / SLOTS_ACROSS),
    });
    return { ...probe, asks, slide: Math.floor(k / SLOTS), table, hatched };
  }),
);
