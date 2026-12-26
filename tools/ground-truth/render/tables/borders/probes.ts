/**
 * Experiment C11 - where a table's borders start and end, what they are drawn as, and the order in
 * which a table's fills, borders, shadows and text are painted.
 *
 * One table per slide, with the same pen written on both sides of every grid edge. `models.ts`
 * draws a probe under each reading, and `analyse.ts` scores them.
 */

import { TABLE_URI } from '../../../model/tables/grid/probes.ts';

export const EMU_PER_POINT = 12700;
/** The grid's corner, in points, unless a table names its own. */
export const ORIGIN = { x: 72, y: 72 } as const;
/** The colour a hard shadow is given, and how far it falls each way: ten points at 45 degrees. */
export const SHADOW = 'FF8000';
export const SHADOW_OFFSET = 10 * Math.SQRT1_2;

/* -------------------------------------------------------------------------- */
/* the tables                                                                 */
/* -------------------------------------------------------------------------- */

export interface Pen {
  /** Points; absent writes no `@w`. */
  readonly w?: number;
  /** `RRGGBB`, or the markup of a fill. */
  readonly ink: string;
  readonly dash?: string;
  readonly cmpd?: 'sng' | 'dbl' | 'tri' | 'thickThin' | 'thinThick';
  readonly cap?: 'flat' | 'sq' | 'rnd';
  readonly algn?: 'ctr' | 'in';
  /** What follows the dash: a join, or an arrowhead at both ends. */
  readonly end?: string;
}

export type Question =
  | 'end'
  | 'meet'
  | 'run'
  | 'cap'
  | 'compound'
  | 'width'
  | 'extras'
  | 'inset'
  | 'order'
  | 'ramps'
  | 'box'
  | 'way'
  | 'diagonal'
  | 'rising'
  | 'lead'
  | 'effects'
  | 'texts';

/** The fixtures: what a line is, and what is painted over what. */
export type Fixture = 'lines' | 'order';
/** Which of them holds the probes of each question. */
export const HELD_IN: { readonly [Q in Question]: Fixture } = {
  end: 'lines',
  meet: 'lines',
  run: 'lines',
  cap: 'lines',
  compound: 'lines',
  width: 'lines',
  extras: 'lines',
  inset: 'lines',
  diagonal: 'lines',
  rising: 'lines',
  lead: 'lines',
  order: 'order',
  ramps: 'order',
  box: 'order',
  way: 'order',
  effects: 'order',
  texts: 'order',
};

type At<T> = (row: number, col: number) => T;

/** One table, whatever it is drawn to ask. */
export interface Sketch {
  readonly id: string;
  readonly origin?: { readonly x: number; readonly y: number };
  readonly cols: readonly number[];
  readonly rows: readonly number[];
  readonly rtl?: boolean;
  /** `[rowSpan, gridSpan]` by the anchor's `row,col`. */
  readonly spans?: Readonly<Record<string, readonly [number, number]>>;
  /** The pen on the edge above (row, col) and on the one before it; none where absent or null. */
  readonly h?: At<Pen | null>;
  readonly v?: At<Pen | null>;
  /** The markup of each cell's fill. */
  readonly fill?: At<string>;
  /** `a:lnTlToBr` and `a:lnBlToTr` by the cell's `row,col`. */
  readonly tlToBr?: Readonly<Record<string, Pen>>;
  readonly blToTr?: Readonly<Record<string, Pen>>;
  /** The children of `a:tblPr`. */
  readonly tblPr?: string;
  /** What every cell says, or each. */
  readonly text?: string | At<string>;
}

export interface Probe extends Sketch {
  readonly asks: Question;
}

export const pen = (w: number, ink = '333333', more: Partial<Pen> = {}): Pen => ({
  w,
  ink,
  ...more,
});
const RED = 'CC2222';
const GREEN = '22AA22';
const BLUE = '2222CC';
export const solid = (rgb: string): string =>
  `<a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill>`;
/** Red to blue with no green in it, by which the analysis knows its strips. */
const gradient = (degrees: 0 | 90): string =>
  `<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="${String(degrees * 60000)}" scaled="0"/></a:gradFill>`;
const GRADIENT = gradient(0);
const ramp = (w: number, degrees: 0 | 90 = 0): Pen => pen(w, gradient(degrees));
const TRIANGLES = '<a:headEnd type="triangle"/><a:tailEnd type="triangle"/>';
const HARD_SHADOW =
  '<a:effectLst><a:outerShdw blurRad="0" dist="127000" dir="2700000" algn="tl" rotWithShape="0">' +
  `<a:srgbClr val="${SHADOW}"/></a:outerShdw></a:effectLst>`;
const none = (): null => null;

const TWO = { cols: [61, 63], rows: [41, 43] };
const THREE = { cols: [61, 62, 63], rows: [41, 42, 43] };
export const uniform = (one: Pen): Pick<Sketch, 'h' | 'v'> => ({ h: () => one, v: () => one });
/** Every edge in a colour of its own, `C` for a horizontal and `D` for a vertical. */
const own = (w: number | ((axis: 'h' | 'v', row: number, col: number) => number)) => {
  const of =
    (axis: 'h' | 'v'): At<Pen> =>
    (row, col) =>
      pen(
        typeof w === 'number' ? w : w(axis, row, col),
        `${axis === 'h' ? 'C' : 'D'}0${String(row)}0${String(col)}0`,
      );
  return { h: of('h'), v: of('v') };
};
const drawn = (id: string, asks: Question, more: Omit<Probe, 'id' | 'asks'>): Probe => ({
  id,
  asks,
  ...more,
});

/** One inner line that stops at a crossing one, whose two halves have widths of their own. */
const stops = (
  id: string,
  axis: 'h' | 'v',
  at: 0 | 1,
  crossing: readonly (Pen | null)[],
): Probe => {
  const line = pen(6, RED);
  const along: At<Pen | null> = (row, col) =>
    (axis === 'v' ? col : row) === 1 && (axis === 'v' ? row : col) === at ? line : null;
  const across: At<Pen | null> = (row, col) =>
    (axis === 'v' ? row : col) === 1 ? (crossing[axis === 'v' ? col : row] ?? null) : null;
  return drawn(
    id,
    'end',
    axis === 'v' ? { ...TWO, v: along, h: across } : { ...TWO, h: along, v: across },
  );
};

/** Two pens in one line, with the crossing line's two halves beyond the point they meet at. */
const meets = (
  id: string,
  axis: 'h' | 'v',
  pens: readonly [Pen, Pen],
  crossing: readonly (Pen | null)[],
  rtl = false,
): Probe => {
  const along: At<Pen | null> = (row, col) =>
    (axis === 'v' ? col : row) === 1 ? (pens[axis === 'v' ? row : col] ?? null) : null;
  const across: At<Pen | null> = (row, col) =>
    (axis === 'v' ? row : col) === 1 ? (crossing[axis === 'v' ? col : row] ?? null) : null;
  return drawn(id, 'meet', {
    ...TWO,
    ...(rtl ? { rtl } : {}),
    ...(axis === 'v' ? { v: along, h: across } : { h: along, v: across }),
  });
};

/** Three edges in one line under a crossing pen, each edge's own from the list. */
const runs = (id: string, pens: readonly (Pen | null)[], more: Partial<Probe> = {}): Probe =>
  drawn(id, 'run', {
    ...THREE,
    h: (row, col) => (row === 1 ? (pens[col] ?? null) : null),
    v: (_, col) => (col === 0 || col === 3 ? pen(5, BLUE) : null),
    ...more,
  });
const dashed = (more: Partial<Pen> = {}, ink = '333333'): Pen =>
  pen(4, ink, { dash: 'dash', ...more });
/** Three neighbours alike but for what the middle one adds. */
const alike = (id: string, more: Partial<Pen>, base: Pen = pen(4), asks: Question = 'run'): Probe =>
  runs(id, [base, { ...base, ...more }, base], { asks });

const BLOCK = { spans: { '0,0': [2, 2] } } as const;

/** Cells that are told apart by a letter each. */
const LETTERS: Pick<Sketch, 'text'> = {
  text: (row, col) => String.fromCharCode('a'.charCodeAt(0) + row * 4 + col),
};

/** A dashed line under a square cap, whose second dash stops `rest` points short of its end. */
const rests = (rest: number): Probe =>
  drawn(`c-sq-rest-${String(rest)}`, 'cap', {
    cols: [44 + rest],
    rows: [41, 43],
    h: (row) => (row === 1 ? dashed({ cap: 'sq' }) : null),
  });
/** The same as a diagonal, three parts across to four down. */
const restsAslant = (rest: number): Probe =>
  drawn(`c-sq-rest-slant-${String(rest)}`, 'cap', {
    cols: [0.6 * (44 + rest)],
    rows: [0.8 * (44 + rest)],
    tlToBr: { '0,0': dashed({ cap: 'sq' }) },
  });

/**
 * A level line, an upright one and a diagonal each way, all of one inset pen: a slanted round is
 * C12's to ask, as only its box is read here.
 */
const insetPen = (name: string, w: number, more: Partial<Pen>): Probe => {
  const one = pen(w, '333333', { algn: 'in', ...more });
  return drawn(`n-${name}`, 'inset', {
    ...TWO,
    h: (row) => (row === 1 ? one : null),
    v: (_, col) => (col === 1 ? one : null),
    ...(more.cap === 'rnd' ? {} : { tlToBr: { '0,0': one }, blToTr: { '1,1': one } }),
  });
};

export const PROBES: readonly Probe[] = [
  drawn('e-sides', 'end', {
    ...TWO,
    h: (row) => (row === 1 ? null : pen(row === 0 ? 6 : 2, row === 0 ? RED : GREEN)),
    v: (_, col) => (col === 1 ? null : pen(col === 0 ? 4 : 8, col === 0 ? BLUE : '333333')),
  }),
  drawn('e-even', 'end', {
    ...TWO,
    h: (row) => (row === 1 ? null : pen(6, RED)),
    v: (_, col) => (col === 1 ? null : pen(6, BLUE)),
  }),
  stops('e-up-wide-after', 'v', 0, [pen(2, BLUE), pen(10, GREEN)]),
  stops('e-up-wide-before', 'v', 0, [pen(10, BLUE), pen(2, GREEN)]),
  stops('e-down', 'v', 1, [pen(2, BLUE), pen(10, GREEN)]),
  stops('e-left', 'h', 0, [pen(2, BLUE), pen(10, GREEN)]),
  stops('e-right', 'h', 1, [pen(10, BLUE), pen(2, GREEN)]),
  stops('e-one-before', 'v', 0, [pen(8, BLUE), null]),
  stops('e-one-after', 'v', 0, [null, pen(8, BLUE)]),
  stops('e-alone', 'v', 0, [null, null]),
  stops('e-alone-across', 'h', 1, [null, null]),
  stops('e-double', 'v', 0, [pen(9, BLUE, { cmpd: 'dbl' }), pen(9, BLUE, { cmpd: 'dbl' })]),
  stops('e-dashed', 'v', 1, [pen(8, BLUE, { dash: 'sysDot' }), null]),
  drawn('e-merged', 'end', { ...THREE, ...BLOCK, ...own((axis) => (axis === 'h' ? 3 : 7)) }),
  drawn('e-merged-inside', 'end', {
    cols: [50, 51, 52, 53],
    rows: [31, 32, 33, 34],
    spans: { '1,1': [2, 2] },
    ...own((axis, row, col) => 2 + ((axis === 'h' ? row : col) % 3) * 3),
  }),

  meets('m-across-none', 'h', [pen(4, RED), pen(10, BLUE)], [null, null]),
  meets('m-across', 'h', [pen(4, RED), pen(10, BLUE)], [pen(6, GREEN), pen(6, GREEN)]),
  meets('m-across-back', 'h', [pen(10, RED), pen(4, BLUE)], [pen(6, GREEN), pen(6, GREEN)]),
  meets('m-across-uneven', 'h', [pen(4, RED), pen(10, BLUE)], [pen(2, GREEN), pen(12, GREEN)]),
  meets('m-across-one', 'h', [pen(4, RED), pen(10, BLUE)], [pen(6, GREEN), null]),
  meets('m-down', 'v', [pen(4, RED), pen(10, BLUE)], [pen(6, GREEN), pen(6, GREEN)]),
  meets('m-down-back', 'v', [pen(10, RED), pen(4, BLUE)], [pen(6, GREEN), pen(6, GREEN)]),
  meets('m-down-uneven', 'v', [pen(3, RED), pen(5, BLUE)], [pen(12, GREEN), pen(2, GREEN)]),
  meets('m-even', 'h', [pen(6, RED), pen(6, BLUE)], [pen(8, GREEN), pen(8, GREEN)]),
  meets('m-rtl', 'h', [pen(4, RED), pen(10, BLUE)], [pen(6, GREEN), pen(6, GREEN)], true),
  meets(
    'm-double',
    'h',
    [pen(6, RED, { cmpd: 'dbl' }), pen(12, BLUE, { cmpd: 'dbl' })],
    [pen(6, GREEN), pen(6, GREEN)],
  ),
  meets(
    'm-dashed',
    'h',
    [pen(4, RED, { dash: 'dash' }), pen(8, BLUE, { dash: 'dash' })],
    [pen(6, GREEN), pen(6, GREEN)],
  ),
  drawn('m-grid', 'meet', { ...THREE, ...own((_, row, col) => 2 + 2 * ((row + 2 * col) % 4)) }),
  drawn('m-grid-rtl', 'meet', {
    ...THREE,
    rtl: true,
    ...own((_, row, col) => 2 + 2 * ((row + 2 * col) % 4)),
  }),

  runs('r-same', [dashed(), dashed(), dashed()]),
  runs('r-colour', [dashed(), dashed({}, RED), dashed()]),
  runs('r-colour-last', [dashed(), dashed(), dashed({}, RED)]),
  runs('r-gap', [dashed(), null, dashed()]),
  runs('r-width', [dashed(), dashed({ w: 6 }), dashed()]),
  runs('r-dash', [dashed(), dashed({ dash: 'sysDot' }), dashed()]),
  runs('r-rtl', [dashed(), dashed(), dashed()], { rtl: true }),
  runs('r-rtl-colour', [dashed(), dashed(), dashed({}, RED)], { rtl: true }),
  drawn('r-down', 'run', {
    ...THREE,
    v: (row, col) => (col === 1 ? dashed() : col === 2 ? dashed({}, row === 1 ? RED : BLUE) : null),
    h: (row) => (row === 0 || row === 3 ? pen(5, GREEN) : null),
  }),
  drawn('r-merged', 'run', { ...THREE, ...BLOCK, ...uniform(dashed()) }),
  alike('r-compound', { cmpd: 'dbl' }),
  alike('r-cap', { cap: 'sq' }),
  alike('r-solid', { dash: 'solid' }),
  alike('r-single', { cmpd: 'sng' }),
  alike('r-flat', { cap: 'flat' }),
  alike('r-join', { end: '<a:bevel/>' }),
  alike('r-no-heads', { end: '<a:headEnd type="none"/><a:tailEnd type="none"/>' }),
  alike('r-centred', { algn: 'ctr' }),
  alike(
    'r-scheme',
    { ink: '<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>' },
    pen(4, '4472C4'),
  ),

  drawn('k-dbl', 'compound', { ...TWO, ...uniform(pen(6, '333333', { cmpd: 'dbl' })) }),
  drawn('k-tri', 'compound', { ...TWO, ...uniform(pen(12, '333333', { cmpd: 'tri' })) }),
  drawn('k-thick-thin', 'compound', {
    ...TWO,
    ...uniform(pen(10, '333333', { cmpd: 'thickThin' })),
  }),
  drawn('k-thin-thick', 'compound', {
    ...TWO,
    ...uniform(pen(10, '333333', { cmpd: 'thinThick' })),
  }),
  drawn('k-thick-thin-rtl', 'compound', {
    ...TWO,
    rtl: true,
    ...uniform(pen(10, '333333', { cmpd: 'thickThin' })),
  }),
  drawn('k-dashed', 'compound', {
    ...TWO,
    ...uniform(pen(6, '333333', { cmpd: 'dbl', dash: 'dash' })),
  }),
  drawn('k-square', 'compound', {
    ...TWO,
    ...uniform(pen(6, '333333', { cmpd: 'dbl', cap: 'sq' })),
  }),

  drawn('c-square', 'cap', { ...TWO, ...uniform(pen(4, '333333', { cap: 'sq' })) }),
  drawn('c-round', 'cap', { ...TWO, ...uniform(pen(4, '333333', { cap: 'rnd' })) }),
  ...(['sq', 'rnd'] as const).flatMap((cap) => [
    // Its last dash is still open where the line ends.
    runs(`c-${cap}-dashed`, Array<Pen>(3).fill(dashed({ cap })), {
      asks: 'cap',
      cols: [61, 62, 71],
    }),
    runs(`c-${cap}-dotted`, Array<Pen>(3).fill(dashed({ cap, dash: 'sysDot' })), { asks: 'cap' }),
    drawn(`c-${cap}-down`, 'cap', {
      ...THREE,
      v: (_, col) => (col === 1 ? pen(6, '333333', { cap, dash: 'dash' }) : null),
    }),
    runs(`c-${cap}-double-dashed`, Array<Pen>(3).fill(dashed({ cap, cmpd: 'dbl', w: 6 })), {
      asks: 'cap',
      cols: [61, 62, 71],
    }),
  ]),
  drawn('c-rnd-double', 'cap', {
    ...TWO,
    ...uniform(pen(6, '333333', { cmpd: 'dbl', cap: 'rnd' })),
  }),
  ...[1, 2, 2.1, 4].map(rests),
  ...[2, 2.1].map(restsAslant),

  drawn('o-all', 'order', {
    ...THREE,
    ...own(4),
    fill: (row, col) => solid(`E${String(row)}E${String(col)}AA`),
    tblPr: solid('F5F5DC'),
    text: 'x',
  }),
  drawn('o-rtl', 'order', {
    ...THREE,
    rtl: true,
    ...own(4),
    fill: (row, col) => solid(`E${String(row)}E${String(col)}AA`),
    text: 'x',
  }),
  drawn('o-merged', 'order', {
    ...THREE,
    ...BLOCK,
    ...own(4),
    fill: (row, col) => solid(`E${String(row)}E${String(col)}AA`),
    text: 'x',
  }),
  drawn('o-diagonals', 'order', {
    ...THREE,
    ...own(4),
    fill: (row, col) => solid(`E${String(row)}E${String(col)}AA`),
    tlToBr: { '1,1': pen(5, 'AA00AA'), '0,2': pen(5, 'AA20AA') },
    blToTr: { '1,1': pen(5, '00AAAA'), '2,0': pen(5, '20AAAA') },
    text: 'x',
  }),

  drawn('g-parted', 'ramps', {
    ...THREE,
    h: (row, col) => (row === 1 ? (col === 1 ? pen(6) : ramp(6)) : null),
  }),
  drawn('g-across', 'ramps', {
    ...THREE,
    h: (row) => (row === 1 ? ramp(6) : null),
    v: () => pen(8, GREEN),
  }),
  drawn('g-down', 'ramps', {
    ...THREE,
    h: () => pen(6, GREEN),
    v: (_, col) => (col === 1 ? ramp(8) : null),
  }),
  drawn('g-outline', 'ramps', {
    ...TWO,
    h: (row) => (row === 1 ? pen(6, GREEN) : ramp(4)),
    v: (_, col) => (col === 1 ? pen(6, BLUE) : ramp(4)),
  }),
  drawn('g-diagonal', 'ramps', {
    ...TWO,
    ...uniform(ramp(4)),
    tlToBr: { '0,0': pen(5, GREEN) },
  }),
  drawn('g-diagonal-ramp', 'ramps', {
    ...TWO,
    ...uniform(pen(4, GREEN)),
    tlToBr: { '0,0': ramp(6) },
    blToTr: { '1,1': pen(5, BLUE), '0,0': pen(5, RED) },
  }),
  drawn('g-dashed', 'ramps', {
    ...TWO,
    h: (row) => (row === 1 ? pen(6, GRADIENT, { dash: 'dash' }) : null),
    v: () => pen(6, GREEN),
  }),
  drawn('g-over-text', 'ramps', { ...TWO, ...uniform(ramp(4)), text: 'x' }),

  drawn('b-uniform', 'box', { ...TWO, ...uniform(ramp(6)) }),
  drawn('b-alone', 'box', { ...THREE, h: (row) => (row === 1 ? ramp(6) : null) }),
  drawn('b-merged-cell', 'box', {
    ...THREE,
    ...BLOCK,
    fill: (row, col) => (row === 0 && col === 0 ? GRADIENT : '<a:noFill/>'),
  }),
  drawn('b-background', 'box', { ...THREE, tblPr: GRADIENT }),
  drawn('b-background-seen', 'box', {
    ...TWO,
    ...uniform(pen(4)),
    tblPr: GRADIENT,
    fill: (row, col) => (row === col ? solid(`E${String(row)}E${String(col)}AA`) : '<a:noFill/>'),
  }),

  drawn('y-uniform', 'way', { ...TWO, ...uniform(ramp(6, 90)) }),
  ...([0, 90] as const).flatMap((degrees) => [
    drawn(`y-level-${String(degrees)}`, 'way', {
      ...THREE,
      h: (row) => (row === 1 ? ramp(6, degrees) : null),
    }),
    drawn(`y-upright-${String(degrees)}`, 'way', {
      ...THREE,
      v: (_, col) => (col === 1 ? ramp(6, degrees) : null),
    }),
  ]),
  drawn('y-slanted', 'way', { ...TWO, tlToBr: { '0,0': ramp(6, 90) } }),

  drawn('d-plain', 'diagonal', {
    ...THREE,
    ...uniform(pen(8)),
    tlToBr: { '1,1': pen(5, RED) },
    blToTr: { '1,1': pen(5, BLUE) },
  }),
  drawn('d-bare', 'diagonal', { ...TWO, tlToBr: { '0,0': pen(5, RED) } }),
  drawn('d-merged', 'diagonal', {
    ...THREE,
    ...BLOCK,
    ...uniform(pen(4)),
    tlToBr: { '0,0': pen(5, RED) },
    blToTr: { '0,0': pen(5, BLUE) },
  }),
  drawn('d-rtl', 'diagonal', {
    ...THREE,
    rtl: true,
    ...uniform(pen(4)),
    tlToBr: { '1,0': pen(5, RED) },
    blToTr: { '2,2': pen(5, BLUE) },
  }),
  drawn('d-square', 'diagonal', { ...TWO, tlToBr: { '0,0': pen(6, RED, { cap: 'sq' }) } }),
  drawn('d-falling', 'diagonal', {
    ...TWO,
    tlToBr: {
      '0,0': pen(10, RED, { cmpd: 'thickThin' }),
      '1,1': pen(4, BLUE, { dash: 'dash' }),
    },
  }),

  drawn('u-double', 'rising', { ...TWO, blToTr: { '1,1': pen(10, BLUE, { cmpd: 'thickThin' }) } }),
  drawn('u-dashed', 'rising', { ...TWO, blToTr: { '1,1': pen(4, BLUE, { dash: 'dash' }) } }),
  drawn('u-both', 'rising', {
    ...TWO,
    blToTr: { '0,0': pen(9, RED, { cmpd: 'thinThick', dash: 'dash' }) },
  }),
  drawn('u-head', 'rising', {
    ...TWO,
    blToTr: { '1,0': pen(4, RED, { end: '<a:headEnd type="triangle"/>' }) },
  }),

  ...(
    [
      ['double', { cmpd: 'thickThin' }],
      ['dashed', { dash: 'dash' }],
      ['head', { end: '<a:headEnd type="triangle"/>' }],
    ] as const
  ).flatMap(([name, more]) => [
    drawn(`l-falling-${name}`, 'lead', {
      ...TWO,
      rtl: true,
      tlToBr: { '0,1': pen(6, RED, more) },
    }),
    drawn(`l-rising-${name}`, 'lead', {
      ...TWO,
      rtl: true,
      blToTr: { '1,0': pen(6, BLUE, more) },
    }),
  ]),

  drawn('x-borders', 'effects', { ...TWO, ...uniform(pen(4)), tblPr: HARD_SHADOW, text: 'x' }),
  drawn('x-some-cells', 'effects', {
    ...TWO,
    ...uniform(pen(4)),
    fill: (row, col) => (row === col ? solid('DDDDDD') : '<a:noFill/>'),
    tblPr: HARD_SHADOW,
    text: 'x',
  }),
  drawn('x-background', 'effects', { ...TWO, tblPr: solid('EEEEEE') + HARD_SHADOW, text: 'x' }),
  drawn('x-everything', 'effects', {
    ...TWO,
    ...uniform(pen(4)),
    fill: () => solid('DDDDDD'),
    tlToBr: { '0,0': pen(5, RED) },
    tblPr: solid('EEEEEE') + HARD_SHADOW,
    text: 'x',
  }),
  drawn('x-text-alone', 'effects', { ...TWO, tblPr: HARD_SHADOW, text: 'x' }),

  drawn('t-plain', 'texts', { ...THREE, ...LETTERS }),
  drawn('t-rtl', 'texts', { ...THREE, rtl: true, ...LETTERS }),
  drawn('t-merged', 'texts', { ...THREE, ...BLOCK, ...LETTERS }),
  drawn('t-merged-inside', 'texts', {
    cols: [50, 51, 52, 53],
    rows: [31, 32, 33, 34],
    spans: { '1,1': [2, 2] },
    ...LETTERS,
  }),

  drawn('i-inset', 'extras', { ...TWO, ...uniform(pen(8, '333333', { algn: 'in' })) }),
  drawn('i-inset-rtl', 'extras', {
    ...TWO,
    rtl: true,
    ...uniform(pen(8, '333333', { algn: 'in' })),
  }),
  drawn('i-inset-double', 'extras', {
    ...TWO,
    ...uniform(pen(9, '333333', { algn: 'in', cmpd: 'thickThin' })),
  }),
  drawn('i-inset-diagonal', 'extras', {
    ...TWO,
    tlToBr: { '0,0': pen(6, RED, { algn: 'in' }) },
  }),
  alike('i-inset-between', { algn: 'in' }, pen(4), 'extras'),
  drawn('i-heads', 'extras', { ...TWO, ...uniform(pen(4, '333333', { end: TRIANGLES })) }),
  drawn('i-heads-dashed', 'extras', {
    ...TWO,
    ...uniform(pen(4, '333333', { dash: 'dash', end: TRIANGLES })),
  }),
  alike('i-head-between', { end: '<a:headEnd type="triangle"/>' }, pen(4), 'extras'),
  drawn('i-heads-diagonal', 'extras', {
    ...TWO,
    tlToBr: { '0,0': pen(4, RED, { end: TRIANGLES }) },
  }),

  insetPen('dash', 4, { dash: 'dash' }),
  insetPen('square', 4, { cap: 'sq' }),
  insetPen('round', 4, { cap: 'rnd' }),
  insetPen('dash-square', 4, { dash: 'dash', cap: 'sq' }),
  insetPen('dash-round', 4, { dash: 'dash', cap: 'rnd' }),
  insetPen('dot-round', 4, { dash: 'sysDot', cap: 'rnd' }),
  insetPen('heads', 4, { end: TRIANGLES }),
  insetPen('dash-heads', 4, { dash: 'dash', end: TRIANGLES }),
  insetPen('double-dash', 6, { dash: 'dash', cmpd: 'dbl' }),
  insetPen('double-square', 6, { cap: 'sq', cmpd: 'dbl' }),
  insetPen('double-round', 6, { cap: 'rnd', cmpd: 'dbl' }),
  insetPen('uneven-heads', 4, { cmpd: 'thickThin', end: TRIANGLES }),
  insetPen('uneven-dash-round', 5, { dash: 'dash', cap: 'rnd', cmpd: 'thickThin' }),
  // Two dashes of 32 points and the gap between them, and what is left of the line.
  ...[4, 4.1].map((rest) =>
    drawn(`n-rest-${String(rest)}`, 'inset', {
      cols: [88 + rest],
      rows: [41, 43],
      h: (row) => (row === 1 ? dashed({ algn: 'in', cap: 'sq' }) : null),
    }),
  ),

  drawn('w-absent', 'width', { ...TWO, ...uniform({ ink: '333333' }) }),
  // A dash is counted in widths, so a quarter of a point more moves it by a point at a time.
  drawn('w-absent-dashed', 'width', { ...TWO, ...uniform({ ink: '333333', dash: 'dash' }) }),
  drawn('w-absent-crossed', 'width', {
    ...TWO,
    h: (row) => (row === 1 ? { ink: '333333' } : pen(8, GREEN)),
    v: (_, col) => (col === 1 ? { ink: '222222' } : pen(8, BLUE)),
  }),
  drawn('w-zero', 'width', { ...TWO, ...uniform(pen(0)) }),
  drawn('w-zero-crossed', 'width', {
    ...TWO,
    h: (row) => (row === 1 ? pen(0, RED) : null),
    v: () => pen(6, BLUE),
  }),
];

/* -------------------------------------------------------------------------- */
/* the markup                                                                 */
/* -------------------------------------------------------------------------- */

const emu = (points: number): string => String(Math.round(points * EMU_PER_POINT));

function lineXml(tag: string, line: Pen | null): string {
  if (line === null) return `<a:${tag}><a:noFill/></a:${tag}>`;
  const attrs = [
    line.w === undefined ? '' : ` w="${emu(line.w)}"`,
    line.cap === undefined ? '' : ` cap="${line.cap}"`,
    line.cmpd === undefined ? '' : ` cmpd="${line.cmpd}"`,
    line.algn === undefined ? '' : ` algn="${line.algn}"`,
  ].join('');
  const fill = line.ink.startsWith('<') ? line.ink : solid(line.ink);
  const dash = line.dash === undefined ? '' : `<a:prstDash val="${line.dash}"/>`;
  return `<a:${tag}${attrs}>${fill}${dash}${line.end ?? ''}</a:${tag}>`;
}

/** The anchor covering (row, col), and its span. */
export function coveringOf(
  table: Sketch,
  row: number,
  col: number,
): { row: number; col: number; rows: number; cols: number } {
  for (const [key, [rows, cols]] of Object.entries(table.spans ?? {})) {
    const [r = 0, c = 0] = key.split(',').map(Number);
    if (row >= r && row < r + rows && col >= c && col < c + cols)
      return { row: r, col: c, rows, cols };
  }
  return { row, col, rows: 1, cols: 1 };
}

/** What the cell at (row, col) says. */
export const textAt = ({ text }: Sketch, row: number, col: number): string | undefined =>
  typeof text === 'function' ? text(row, col) : text;

const textXml = (text: string | undefined): string => {
  const paragraph =
    text === undefined
      ? '<a:p><a:endParaRPr lang="en-US" sz="600"/></a:p>'
      : `<a:p><a:r><a:rPr lang="en-US" sz="1200"><a:latin typeface="Arial"/></a:rPr><a:t>${text}</a:t></a:r></a:p>`;
  return `<a:txBody><a:bodyPr/><a:lstStyle/>${paragraph}</a:txBody>`;
};

function cellXml(table: Sketch, row: number, col: number): string {
  const { rows, cols, ...anchor } = coveringOf(table, row, col);
  if (anchor.row !== row || anchor.col !== col) {
    const flags =
      (anchor.row === row ? ` rowSpan="${String(rows)}"` : '') +
      (anchor.col === col ? ` gridSpan="${String(cols)}"` : '') +
      (anchor.col === col ? '' : ' hMerge="1"') +
      (anchor.row === row ? '' : ' vMerge="1"');
    return `<a:tc${flags}>${textXml(undefined)}<a:tcPr/></a:tc>`;
  }
  const span =
    (rows === 1 ? '' : ` rowSpan="${String(rows)}"`) +
    (cols === 1 ? '' : ` gridSpan="${String(cols)}"`);
  const h = table.h ?? none;
  const v = table.v ?? none;
  const key = `${String(row)},${String(col)}`;
  const diagonal = (tag: string, all: Sketch['tlToBr']): string => {
    const line = all?.[key];
    return line === undefined ? '' : lineXml(tag, line);
  };
  const lines =
    lineXml('lnL', v(row, col)) +
    lineXml('lnR', v(row, col + cols)) +
    lineXml('lnT', h(row, col)) +
    lineXml('lnB', h(row + rows, col)) +
    diagonal('lnTlToBr', table.tlToBr) +
    diagonal('lnBlToTr', table.blToTr);
  return `<a:tc${span}>${textXml(textAt(table, row, col))}<a:tcPr>${lines}${table.fill?.(row, col) ?? ''}</a:tcPr></a:tc>`;
}

export function tableXml(table: Sketch): string {
  const rtl = table.rtl === true ? ' rtl="1"' : '';
  const grid = table.cols.map((w) => `<a:gridCol w="${emu(w)}"/>`).join('');
  const rows = table.rows
    .map(
      (height, row) =>
        `<a:tr h="${emu(height)}">${table.cols.map((_, col) => cellXml(table, row, col)).join('')}</a:tr>`,
    )
    .join('');
  return `<a:tbl><a:tblPr${rtl}>${table.tblPr ?? ''}</a:tblPr><a:tblGrid>${grid}</a:tblGrid>${rows}</a:tbl>`;
}

const sum = (values: readonly number[]): number => values.reduce((a, b) => a + b, 0);

export function frameXml(table: Sketch, id = 2): string {
  const at = table.origin ?? ORIGIN;
  return (
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${String(id)}" name="${table.id}"/><p:cNvGraphicFramePr>` +
    `<a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>` +
    `<p:xfrm><a:off x="${emu(at.x)}" y="${emu(at.y)}"/><a:ext cx="${emu(sum(table.cols))}" cy="${emu(sum(table.rows))}"/></p:xfrm>` +
    `<a:graphic><a:graphicData uri="${TABLE_URI}">${tableXml(table)}</a:graphicData></a:graphic></p:graphicFrame>`
  );
}
