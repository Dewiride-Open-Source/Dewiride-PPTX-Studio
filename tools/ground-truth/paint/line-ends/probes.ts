/**
 * Experiment C13 - what an arrowhead is, where the line under it stops, and which way it points;
 * where the dashes of a line begin and what a square cap adds to them; and the border of a picture.
 *
 * Every probe is one line in a colour of its own, which is how `analyse.ts` finds what was painted
 * of it; those that ask which pixels a line takes, or what shows through it, are black and read off a
 * picture. `models.ts` and `pixels.ts` draw a probe under each reading, and `analyse.ts` scores them.
 */

export const EMU_PER_POINT = 12700;

export type EndType = 'triangle' | 'stealth' | 'diamond' | 'oval' | 'arrow';
export type EndSize = 'sm' | 'med' | 'lg';
export interface End {
  readonly type: EndType;
  readonly len: EndSize;
  readonly w: EndSize;
}

export type Point = readonly [x: number, y: number];

export interface Run {
  readonly points: readonly Point[];
  readonly closed?: boolean;
  /** Its `a:path` says `stroke="0"`. */
  readonly unstroked?: boolean;
  /** Its `a:path` says `extrusionOk="0"`. */
  readonly flat?: boolean;
}

/** The outline a pen follows, in points from the shape's corner. */
export type Track =
  | { readonly kind: 'line'; readonly to: Point }
  /** A `custGeom`: each run of points a subpath, ended with a close where it is closed. */
  | {
      readonly kind: 'points';
      readonly runs: readonly Run[];
      /** An `a:path` to each run, not one to all. */
      readonly apart?: boolean;
      /** Its `a:path` says how large it is, so that it is stretched with its shape. */
      readonly sized?: boolean;
    }
  /** The preset `bentConnector3`, which turns down half way. */
  | { readonly kind: 'elbow'; readonly to: Point }
  /** The preset arc: a quarter of the ellipse in a box, from its top round to its right. */
  | { readonly kind: 'arc'; readonly width: number; readonly height: number }
  /** The preset ellipse, the preset rectangle and the one with round corners. */
  | { readonly kind: 'oval' | 'box' | 'rounded'; readonly width: number; readonly height: number }
  /** The preset `curvedConnector3`, which swings down half way. */
  | { readonly kind: 'swing'; readonly to: Point }
  /** A `custGeom` as large as where it ends, which one cubic curve goes to. */
  | { readonly kind: 'curve'; readonly by: readonly [Point, Point]; readonly to: Point };

export type Question =
  | 'head'
  | 'cut'
  | 'pen'
  | 'turn'
  | 'order'
  | 'cap'
  | 'join'
  | 'dash'
  | 'short'
  | 'parts'
  | 'square'
  | 'round'
  | 'seam'
  | 'grid'
  | 'turned'
  | 'thin'
  | 'clear'
  | 'curve'
  | 'corner'
  | 'inset'
  | 'side'
  | 'doubled'
  | 'grown'
  | 'chords'
  | 'steps'
  | 'slight'
  | 'border'
  | 'least'
  | 'rounds';

export interface Probe {
  readonly id: string;
  readonly asks: Question;
  readonly track: Track;
  /** Points. */
  readonly w: number;
  readonly head?: End;
  readonly tail?: End;
  readonly cap?: 'sq' | 'rnd';
  readonly cmpd?: 'dbl';
  readonly algn?: 'in';
  /** A preset, or a dash and a gap of its own, in pens. */
  readonly dash?: 'dash' | 'sysDot' | readonly [on: number, off: number];
  readonly join?: 'round' | 'bevel' | 'miter';
  /** How its shape is mirrored. */
  readonly flips?: readonly ('h' | 'v')[];
  /** How far its shape is turned to the right once it is mirrored, in degrees. */
  readonly turn?: number;
  /** How far past a whole point its corner is. */
  readonly off?: Point;
  /** How much its ink hides, in hundredths; all where it does not say. */
  readonly alpha?: number;
  /** Its shape is a picture, and the line its border. */
  readonly on?: 'picture';
}

/**
 * The fixture that answers a question: an EMF's figures, or a picture's pixels, with an inset pen
 * or without.
 */
export type Fixture = 'figures' | 'pixels' | 'thin' | 'inset' | 'curved';
export const ANSWERED_BY: Readonly<Record<Question, Fixture>> = {
  head: 'figures',
  cut: 'figures',
  pen: 'figures',
  turn: 'figures',
  order: 'figures',
  cap: 'figures',
  join: 'figures',
  dash: 'figures',
  short: 'figures',
  parts: 'figures',
  square: 'figures',
  round: 'figures',
  seam: 'figures',
  grid: 'pixels',
  turned: 'pixels',
  thin: 'thin',
  clear: 'pixels',
  curve: 'pixels',
  corner: 'pixels',
  inset: 'inset',
  side: 'inset',
  doubled: 'inset',
  grown: 'inset',
  chords: 'curved',
  steps: 'curved',
  slight: 'figures',
  border: 'figures',
  least: 'figures',
  rounds: 'figures',
};

/** Whether a probe is read off a picture, and not off the figures of an EMF. */
export const isPictured = ({ asks }: Pick<Probe, 'asks'>): boolean =>
  ANSWERED_BY[asks] !== 'figures';

export const END_TYPES: readonly EndType[] = ['triangle', 'stealth', 'diamond', 'oval', 'arrow'];
const SIZES: readonly EndSize[] = ['sm', 'med', 'lg'];

export const end = (type: EndType, len: EndSize = 'med', w: EndSize = len): End => ({
  type,
  len,
  w,
});
const straight = (length: number): Track => ({ kind: 'line', to: [length, 0] });
const through = (...points: Point[]): Track => ({ kind: 'points', runs: [{ points }] });
const probe = (
  id: string,
  asks: Question,
  track: Track,
  w: number,
  more: Partial<Probe> = {},
): Probe => ({ id, asks, track, w, ...more });

const TRIANGLE = end('triangle');
const LONG = straight(150);
/** Its first corner lies inside every large head, and its next one outside. */
const HOOK = through([0, 0], [10, 14], [70, 20], [130, 60]);
const QUARTER: Track = { kind: 'arc', width: 160, height: 160 };
/** All of it, bend and end, lies inside a large head. */
const HOOKED = through([0, 0], [16, 0], [16, 12]);
/** The track of a `bentConnector3` whose two level ends are shorter than a head. */
const BENT = through([0, 0], [20, 0], [20, 90], [40, 90]);
const UPPER: Run = {
  points: [
    [0, 0],
    [60, 0],
  ],
};
const LOWER: Run = {
  points: [
    [80, 30],
    [140, 30],
  ],
};
const LOWEST: Run = {
  points: [
    [0, 70],
    [60, 70],
  ],
};
const WEDGE: Run = {
  points: [
    [0, 0],
    [40, 0],
    [40, 30],
  ],
  closed: true,
};
const SUNKEN: Run = {
  points: [
    [80, 30],
    [120, 30],
    [120, 60],
  ],
  closed: true,
};
const BOX: readonly Point[] = [
  [0, 0],
  [100, 0],
  [100, 60],
  [0, 60],
];
const round = (points: readonly Point[], closed: boolean): Track => ({
  kind: 'points',
  runs: [{ points, closed }],
});
/** The four quarters of a pixel a corner can lie in, a pixel being a point. */
const OFFSETS: readonly Point[] = [
  [0, 0],
  [0.25, 0.5],
  [0.5, 0.25],
  [0.75, 0.75],
];
/** Lines that bend, and end, in other quarters of a pixel than their shape's corner is in. */
const BENT_BETWEEN: readonly Point[] = [
  [0, 0],
  [20.25, 0],
  [20.25, 30.5],
  [44.75, 30.5],
];
const SLANTED_BETWEEN: readonly Point[] = [
  [4.25, 3.5],
  [20.5, 24.75],
  [41.75, 9.25],
];
const sized = (...points: Point[]): Track => ({ kind: 'points', runs: [{ points }], sized: true });
const ELBOW_BETWEEN: Track = { kind: 'elbow', to: [44.75, 30.5] };
/** One line at each of the offsets. */
const offset = (id: string, track: Track, w: number, more: Partial<Probe>): Probe[] => {
  const asks = more.turn === undefined ? 'grid' : 'turned';
  return OFFSETS.map((off, i) => probe(`${id}-${String(i)}`, asks, track, w, { ...more, off }));
};

/** A line one pixel wide. */
const thin = (id: string, track: Track, more: Partial<Probe> = {}): Probe =>
  probe(`f-${id}`, 'thin', track, more.w ?? 1, { off: [0.25, 0.5], ...more });

/** Curves of one pixel: an S, one that leans, one that climbs and one that turns back on itself. */
const CURVES = {
  curve: {
    by: [
      [26, 0],
      [14, 24],
    ],
    to: [40, 24],
  },
  leaning: {
    by: [
      [10, 9],
      [28, 2],
    ],
    to: [40.5, 12.25],
  },
  climbing: {
    by: [
      [0, 18],
      [16, 20],
    ],
    to: [14, 40],
  },
  doubling: {
    by: [
      [64, 4],
      [-22, 20],
    ],
    to: [40, 24],
  },
} as const;

/** A line half of what is under shows through, off the whole pixels. */
const clear = (id: string, track: Track, w: number, more: Partial<Probe> = {}): Probe =>
  probe(id, 'clear', track, w, { alpha: 50, off: [0.25, 0.5], ...more });
/** Two runs of a pen, in one `a:path` or one each. */
const pair = (a: readonly Point[], b: readonly Point[], apart: boolean): Track => ({
  kind: 'points',
  runs: [{ points: a }, { points: b }],
  apart,
});
const crossed = (apart: boolean): Track =>
  pair(
    [
      [0, 20],
      [40, 20],
    ],
    [
      [20, 0],
      [20, 40],
    ],
    apart,
  );
const meeting = (apart: boolean): Track =>
  pair(
    [
      [0, 0],
      [40, 20],
    ],
    [
      [0, 40],
      [40, 20],
    ],
    apart,
  );

/** A line that asks for its pen inside an outline it does not have. */
const inset = (id: string, track: Track, w: number, more: Partial<Probe> = {}): Probe =>
  probe(id, 'inset', track, w, { algn: 'in', ...more });

/** An inset pen on closed outlines, in one `a:path` or one each. */
const loops = (
  id: string,
  asks: 'side' | 'doubled' | 'grown',
  outlines: readonly (readonly Point[])[],
  w: number,
  { apart, ...more }: Partial<Probe> & { readonly apart?: boolean } = {},
): Probe => {
  const runs = outlines.map((points): Run => ({ points, closed: true }));
  const track: Track = { kind: 'points', runs, ...(apart === undefined ? {} : { apart }) };
  return probe(id, asks, track, w, { algn: 'in', ...more });
};
const PLATE: readonly Point[] = [
  [0, 0],
  [50, 0],
  [50, 30],
  [0, 30],
];
const PLATE_BESIDE = PLATE.map(([x, y]): Point => [x + 70, y]);
const BESIDE: Run = {
  points: [
    [70, 10],
    [110, 10],
  ],
};
const NOTCHED: readonly Point[] = [
  [0, 0],
  [50, 0],
  [50, 15],
  [20, 15],
  [20, 30],
  [0, 30],
];
const SAIL: readonly Point[] = [
  [20, 0],
  [50, 30],
  [0, 30],
];
/** No two of its corners are level or upright, and none is over the middle. */
const STONE: readonly Point[] = [
  [12, 0],
  [50, 6],
  [44, 30],
  [9, 33],
  [0, 14],
];
const EIGHT: readonly Point[] = [
  [0, 0],
  [50, 30],
  [50, 0],
  [0, 30],
];
/** A star drawn in one go: it turns one way at every corner, and twice round in all. */
const TWICE_ROUND: readonly Point[] = [
  [30, 0],
  [48, 57],
  [0, 22],
  [60, 22],
  [12, 57],
];
/** A corner of its outline is on a straight side. */
const PLATE_IN_FIVE: readonly Point[] = [[0, 0], [25, 0], ...PLATE.slice(1)];
/** Away from its shape's corner, so that it does not fill the shape's box. */
const PLATE_SET_IN = PLATE.map(([x, y]): Point => [x + 30, y + 20]);
const FLAT = PLATE.map(([x]): Point => [x, 0]);
const FLAT_UPRIGHT = PLATE.map(([, y]): Point => [0, y]);
const THERE_AND_BACK: readonly Point[] = [
  [0, 0],
  [40, 0],
];
const THERE_AND_BACK_ASLANT: readonly Point[] = [
  [0, 0],
  [40, 13],
];
const ELBOW: readonly Point[] = [
  [0, 0],
  [40, 0],
  [40, 30],
];

/** An inset pen along a curve. */
const bowed = (id: string, track: Track, w: number, more: Partial<Probe> = {}): Probe =>
  probe(`b-${id}`, 'chords', track, w, { algn: 'in', ...more });
const curve = (of: keyof typeof CURVES): Track => ({ kind: 'curve', ...CURVES[of] });
const SWING: Track = { kind: 'swing', to: [40, 24] };
const ARC: Track = { kind: 'arc', width: 60, height: 40 };
const OVAL: Track = { kind: 'oval', width: 50, height: 30 };
const ROUNDED: Track = { kind: 'rounded', width: 50, height: 30 };

/** An inset pen round one turn of so many degrees, to the right or, under none, to the left. */
const turning = (by: number, w: number, join: 'round' | 'bevel' | 'miter'): Probe => {
  const angle = (by * Math.PI) / 180;
  const [on, down] = [30 * Math.cos(angle), 30 * Math.sin(angle)];
  const above = Math.max(0, -down);
  const track = through([0, above], [30, above], [30 + on, above + down]);
  return probe(`k-${join}-${String(w)}-${String(by)}`, 'slight', track, w, { algn: 'in', join });
};

/**
 * A picture's border, dashed as only figures show where its dashes lie; none of them ends on a corner,
 * which only a sum's noise would put on one side of it.
 */
const framed = (id: string, track: Track, w: number, more: Partial<Probe> = {}): Probe =>
  probe(`x-${id}`, 'border', track, w, { on: 'picture', dash: 'dash', ...more });
const FRAME: Track = { kind: 'box', width: 61.25, height: 38.5 };
/** Its corners, away from a shape's own by so much. */
const box = (width: number, height: number, x = 0, y = x): readonly Point[] => [
  [x, y],
  [x + width, y],
  [x + width, y + height],
  [x, y + height],
];
const around = (...points: Point[]): Track => round(points, true);
/** Outlines round pictures in one `a:path`, or one each. */
const rings = (apart: boolean, ...outlines: (readonly Point[])[]): Track => ({
  kind: 'points',
  runs: outlines.map((points): Run => ({ points, closed: true })),
  apart,
});
/** A run in an `a:path` that says it is flat. */
const flat = (run: Run): Track => ({ kind: 'points', runs: [{ ...run, flat: true }], apart: true });
const MAT = box(81, 61);
const OPENING = box(51, 29.5, 15);
/** A box with a notch in the middle of its foot. */
const footed = (across: number): Track => {
  const [left, right] = [30 - across / 2, 30 + across / 2];
  const foot: Point[] = [
    [right, 38.5],
    [right, 20],
    [left, 20],
    [left, 38.5],
  ];
  return around(...box(61.25, 38.5).slice(0, 3), ...foot, [0, 38.5]);
};

/** Dashes and gaps of next to nothing, along a line that is long enough to add them up. */
const least = (
  id: string,
  dash: readonly [on: number, off: number],
  w: number,
  more: Partial<Probe> = {},
): Probe =>
  probe(`y-${id}`, 'least', through([0, 0], [200, 0], [200, 31], [0, 31]), w, { dash, ...more });

/** An inset pen whose round join turns more than a quarter. */
const rounding = (by: number, w: number): Probe => ({
  ...turning(by, w, 'round'),
  id: `z-${String(w)}-${String(-by)}`,
  asks: 'rounds',
});

/** Several runs under one pen with a head at both its ends, in one `a:path` or one each. */
const parts = (id: string, runs: readonly Run[], apart = false): Probe =>
  probe(id, 'parts', { kind: 'points', runs, apart }, 6, { head: TRIANGLE, tail: TRIANGLE });

export const PROBES: readonly Probe[] = [
  ...END_TYPES.flatMap((type) =>
    SIZES.flatMap((len) =>
      SIZES.map((w) =>
        probe(`h-${type}-${len}-${w}`, 'head', LONG, 8, { tail: end(type, len, w) }),
      ),
    ),
  ),

  ...(['triangle', 'stealth', 'arrow'] as const).flatMap((type) =>
    SIZES.map((len) => probe(`u-${type}-${len}`, 'cut', LONG, 5, { head: end(type, len, 'lg') })),
  ),
  probe('u-both', 'cut', LONG, 6, { head: end('oval'), tail: TRIANGLE }),
  probe('u-double', 'cut', LONG, 9, { tail: TRIANGLE, cmpd: 'dbl' }),
  probe('u-slanted', 'cut', { kind: 'line', to: [140, 56] }, 6, { tail: TRIANGLE }),

  ...[0.25, 0.75, 1.5, 2, 2.5, 6].flatMap((w) => [
    probe(`p-triangle-${String(w)}`, 'pen', LONG, w, { tail: TRIANGLE }),
    probe(`p-arrow-${String(w)}`, 'pen', LONG, w, { tail: end('arrow') }),
  ]),

  ...END_TYPES.flatMap((type) => [
    probe(`t-arc-${type}`, 'turn', QUARTER, 8, { head: end(type, 'lg'), tail: end(type, 'lg') }),
    probe(`t-arc-${type}-short`, 'turn', QUARTER, 8, { tail: end(type, 'sm', 'lg') }),
    probe(`t-hook-${type}`, 'turn', HOOK, 8, { head: end(type, 'lg') }),
  ]),

  probe('o-bent', 'order', BENT, 8, { head: end('triangle', 'lg'), tail: end('triangle', 'lg') }),
  probe('o-bent-arrow', 'order', BENT, 8, { head: end('arrow', 'lg'), tail: end('stealth', 'lg') }),
  probe('o-short', 'order', straight(19), 8, { head: TRIANGLE, tail: TRIANGLE }),
  probe('o-short-uneven', 'order', straight(30), 8, {
    head: end('triangle', 'lg'),
    tail: end('triangle', 'sm'),
  }),
  probe('o-short-hooked', 'order', HOOKED, 8, {
    head: end('triangle', 'lg'),
    tail: end('triangle', 'lg'),
  }),

  probe('c-square', 'cap', LONG, 6, { tail: TRIANGLE, cap: 'sq' }),
  probe('c-square-both', 'cap', LONG, 6, { head: TRIANGLE, tail: TRIANGLE, cap: 'sq' }),
  probe('c-round', 'cap', LONG, 6, { tail: TRIANGLE, cap: 'rnd' }),
  probe('c-round-both', 'cap', LONG, 6, { head: TRIANGLE, tail: TRIANGLE, cap: 'rnd' }),
  probe('c-round-arrow', 'cap', LONG, 6, { tail: end('arrow', 'lg'), cap: 'rnd' }),
  probe('c-square-arrow', 'cap', LONG, 6, { tail: end('arrow', 'lg'), cap: 'sq' }),
  probe('c-square-oval', 'cap', LONG, 6, { tail: end('oval', 'sm'), cap: 'sq' }),

  ...(['round', 'bevel', 'miter'] as const).map((join) =>
    probe(`j-${join}`, 'join', LONG, 8, { tail: end('arrow'), join }),
  ),

  probe('d-tail', 'dash', LONG, 4, { tail: TRIANGLE, dash: 'dash' }),
  probe('d-head', 'dash', LONG, 4, { head: TRIANGLE, dash: 'dash' }),
  probe('d-both', 'dash', LONG, 4, { head: TRIANGLE, tail: TRIANGLE, dash: 'dash' }),
  probe('d-arrow', 'dash', LONG, 4, { head: end('arrow', 'lg'), dash: 'dash' }),

  probe('s-just-under', 'short', straight(19), 8, { tail: TRIANGLE }),
  probe('s-just-over', 'short', straight(22), 8, { tail: TRIANGLE }),
  probe('s-both-under', 'short', straight(39), 8, { head: TRIANGLE, tail: TRIANGLE }),
  probe('s-both-over', 'short', straight(56), 8, { head: TRIANGLE, tail: TRIANGLE }),
  probe('s-hooked', 'short', HOOKED, 8, { head: end('triangle', 'lg') }),
  probe('s-returned', 'short', through([0, 0], [10, 0], [0, 0]), 8, {
    head: end('triangle', 'lg'),
  }),

  parts('m-runs', [UPPER, LOWER]),
  parts('m-paths', [UPPER, LOWER], true),
  parts('m-three-paths', [UPPER, LOWER, LOWEST], true),
  parts('m-closed-first', [WEDGE, LOWER]),
  parts('m-closed-last', [UPPER, SUNKEN]),
  parts('m-path-closed-first', [WEDGE, LOWER], true),
  parts('m-path-closed-last', [UPPER, SUNKEN], true),
  parts('m-path-unstroked-first', [{ ...UPPER, unstroked: true }, LOWER], true),
  parts('m-path-unstroked-last', [UPPER, { ...LOWER, unstroked: true }], true),

  probe('q-ends-in-dash', 'square', LONG, 4, { dash: 'dash', cap: 'sq' }),
  probe('q-ends-in-gap', 'square', straight(160), 4, { dash: 'dash', cap: 'sq' }),
  probe('q-ends-with-dash', 'square', straight(156), 4, { dash: 'dash', cap: 'sq' }),
  probe('q-ends-with-gap', 'square', straight(140), 4, { dash: 'dash', cap: 'sq' }),
  probe('q-ends-near-dash', 'square', straight(158), 4, { dash: 'dash', cap: 'sq' }),
  probe('q-ends-past-dash', 'square', straight(158.25), 4, { dash: 'dash', cap: 'sq' }),
  probe('q-turns-past-dash', 'square', through([0, 0], [157, 0], [157, 1]), 4, {
    dash: 'dash',
    cap: 'sq',
  }),
  probe('q-tail', 'square', straight(154), 4, { dash: 'dash', cap: 'sq', tail: TRIANGLE }),
  probe('q-closed', 'square', round(BOX, true), 4, { dash: 'dash', cap: 'sq' }),
  probe('q-dots', 'square', straight(90), 4, { dash: 'sysDot', cap: 'sq' }),

  probe('n-line', 'round', LONG, 6, { dash: 'dash', cap: 'rnd' }),
  probe('n-tail', 'round', LONG, 6, { dash: 'dash', cap: 'rnd', tail: TRIANGLE }),
  probe('n-open', 'round', round([...BOX, [0, 0]], false), 6, { dash: 'dash', cap: 'rnd' }),
  probe('n-box', 'round', round(BOX, true), 6, { dash: 'dash', cap: 'rnd' }),
  probe('n-returned', 'round', round([...BOX, [0, 0]], true), 5, { dash: 'dash', cap: 'rnd' }),
  probe('n-dots', 'round', round(BOX, true), 9, { dash: 'sysDot', cap: 'rnd' }),
  probe('n-small-dots', 'round', round(BOX, true), 2, { dash: 'sysDot', cap: 'rnd' }),

  probe('r-box', 'seam', round(BOX, true), 4, { dash: 'dash' }),
  probe('r-box-gap', 'seam', round(BOX, true), 6, { dash: 'dash' }),
  probe('r-wedge', 'seam', round(WEDGE.points, true), 3, { dash: 'dash' }),
  probe('r-returned', 'seam', round([...BOX, [0, 0]], true), 4, { dash: 'dash' }),
  probe('r-returned-twice', 'seam', round([...BOX, [0, 0], [0, 0]], true), 4.5, { dash: 'dash' }),
  probe('r-open', 'seam', round([...BOX, [0, 0]], false), 4.5, { dash: 'dash' }),

  ...[1, 2, 3].flatMap((w) => [
    ...offset(`g-triangle-${String(w)}`, straight(40), w, { tail: TRIANGLE }),
    ...offset(`g-dots-${String(w)}`, straight(24), w, { dash: 'sysDot', cap: 'rnd' }),
  ]),
  ...offset('g-stealth', straight(40), 1, { tail: end('stealth', 'lg') }),
  ...offset('g-diamond', straight(40), 1, { tail: end('diamond') }),
  ...offset('g-upright', { kind: 'line', to: [0, 40] }, 1, { tail: TRIANGLE }),
  ...offset('g-slanted', { kind: 'line', to: [40, 13] }, 1, { tail: TRIANGLE }),
  ...offset('g-slanted-wide', { kind: 'line', to: [40, 13] }, 4, { tail: TRIANGLE }),
  ...offset('g-dashes', straight(40), 3, { dash: 'dash', cap: 'rnd' }),
  ...[1, 3].flatMap((w) => offset(`g-round-${String(w)}`, straight(40), w, { cap: 'rnd' })),
  ...[2, 3].flatMap((w) => [
    ...offset(`g-bent-${String(w)}`, through(...BENT_BETWEEN), w, { tail: TRIANGLE }),
    ...offset(`g-bent-sized-${String(w)}`, sized(...BENT_BETWEEN), w, { tail: TRIANGLE }),
    ...offset(`g-elbow-${String(w)}`, ELBOW_BETWEEN, w, { tail: TRIANGLE }),
  ]),
  ...offset('g-bent-round', through(...SLANTED_BETWEEN), 3, { cap: 'rnd' }),
  ...offset('g-bent-sized-round', sized(...SLANTED_BETWEEN), 2, { cap: 'rnd' }),
  ...offset('g-bent-plain', sized(...BENT_BETWEEN), 4, {}),
  ...offset('g-uneven', { kind: 'line', to: [40.5, 13.25] }, 3, { tail: TRIANGLE }),

  ...[1, 2].flatMap((w) =>
    offset(`g-turned-${String(w)}`, straight(40), w, { tail: TRIANGLE, turn: 30 }),
  ),
  ...offset('g-turned-uneven', straight(40), 2.4, { cap: 'rnd', turn: 30 }),
  ...offset('g-turned-headed', straight(40), 3.6, { tail: TRIANGLE, turn: 340 }),
  ...offset('g-turned-thin', straight(40), 0.5, { cap: 'rnd', turn: 200 }),
  ...offset('g-turned-quarter', straight(40), 1, { tail: TRIANGLE, turn: 90 }),
  ...offset('g-turned-slanted', { kind: 'line', to: [40, 13] }, 3, { tail: TRIANGLE, turn: 270 }),

  thin('level', straight(40)),
  thin('upright', { kind: 'line', to: [0, 40] }),
  ...(
    [
      ['shallow', [40, 13]],
      ['diagonal', [30, 30]],
      ['steep', [9, 40]],
    ] as const
  ).flatMap(([slope, to]) => [
    thin(slope, { kind: 'line', to }),
    thin(`${slope}-upended`, { kind: 'line', to }, { flips: ['v'] }),
  ]),
  ...[0, 0.25, 0.75, 1.25, 1.49].map((w) =>
    thin(`w-${String(w)}`, { kind: 'line', to: [40, 13] }, { w }),
  ),
  ...(['sq', 'rnd'] as const).flatMap((cap) => [
    thin(`level-${cap}`, straight(40), { cap }),
    thin(`shallow-${cap}`, { kind: 'line', to: [40, 13] }, { cap }),
  ]),
  ...(['round', 'miter', 'bevel'] as const).flatMap((join) => [
    thin(`bent-${join}`, through(...BENT_BETWEEN), { join }),
    thin(`bent-slanted-${join}`, through(...SLANTED_BETWEEN), { join }),
  ]),
  thin('box', round(PLATE, true)),
  thin('stone', round(STONE, true)),
  thin('clear', crossed(false), { alpha: 50 }),
  thin('dashed', { kind: 'line', to: [40, 13] }, { dash: 'dash' }),
  thin('dashed-square', { kind: 'line', to: [40, 13] }, { dash: 'dash', cap: 'sq' }),
  thin('headed', { kind: 'line', to: [40, 13] }, { tail: TRIANGLE }),
  thin('turned', straight(40), { turn: 30 }),
  thin('turned-square', straight(40), { turn: 30, cap: 'sq' }),
  thin('turned-thinner', { kind: 'line', to: [40, 13] }, { turn: 30, w: 0.5 }),
  ...[90, 180, 270].map((turn) =>
    thin(`turned-${String(turn)}`, { kind: 'line', to: [40, 13] }, { turn }),
  ),
  thin('turned-level', straight(40), { turn: 270 }),
  ...Object.entries(CURVES).map(([id, curve]) => thin(id, { kind: 'curve', ...curve })),
  thin('curve-upended', { kind: 'curve', ...CURVES.curve }, { flips: ['v'] }),
  thin('swing', { kind: 'swing', to: [40, 24] }),
  thin('swing-uneven', { kind: 'swing', to: [40.25, 24.5] }, { off: [0.75, 0.25], w: 0.5 }),
  thin('swing-turned', { kind: 'swing', to: [40.25, 24.5] }, { turn: 180 }),
  thin('arc', { kind: 'arc', width: 60, height: 40 }),

  ...END_TYPES.map((type) => clear(`v-${type}`, straight(40), 5, { tail: end(type) })),
  clear('v-notched', straight(40), 4, { tail: end('stealth', 'lg', 'sm') }),
  ...OFFSETS.map((off, i) =>
    clear(`v-thin-${String(i)}`, straight(40), 1, { tail: end('stealth', 'lg'), off }),
  ),
  clear('v-both', straight(50), 6, { head: TRIANGLE, tail: end('oval') }),
  clear('v-round', straight(40), 6, { tail: TRIANGLE, cap: 'rnd' }),
  clear('v-slanted', { kind: 'line', to: [40, 13] }, 4, { tail: TRIANGLE }),
  clear('v-dashes', straight(48), 4, { tail: end('oval'), dash: 'dash' }),
  clear('v-double', straight(40), 9, { tail: end('triangle', 'sm'), cmpd: 'dbl' }),
  clear('v-crossed', crossed(false), 6),
  clear('v-crossed-paths', crossed(true), 6),
  clear('v-meeting', meeting(false), 4, { tail: TRIANGLE }),
  clear('v-meeting-paths', meeting(true), 4, { tail: TRIANGLE }),

  ...[2, 3, 4, 5, 6, 7, 8, 9, 10].map((w) =>
    probe(`e-${String(w)}`, 'curve', straight(60), w, { tail: end('oval') }),
  ),
  probe('e-long', 'curve', straight(60), 6, { tail: end('oval', 'lg', 'sm') }),
  probe('e-wide', 'curve', straight(60), 6, { tail: end('oval', 'sm', 'lg') }),

  ...SIZES.flatMap((len) =>
    SIZES.map((w) =>
      probe(`a-${len}-${w}`, 'corner', straight(70), 10, { tail: end('arrow', len, w) }),
    ),
  ),
  probe('a-thin', 'corner', straight(70), 1, { tail: end('arrow', 'lg') }),
  probe('a-slanted', 'corner', { kind: 'line', to: [70, 25] }, 6, { tail: end('arrow') }),

  inset('i-level', straight(40), 6),
  inset('i-back', through([40, 0], [0, 0]), 6),
  inset('i-odd', straight(40), 3),
  inset('i-upright', { kind: 'line', to: [0, 40] }, 6),
  inset('i-slanted', { kind: 'line', to: [40, 13] }, 4),
  inset('i-headed', straight(40), 6, { tail: TRIANGLE }),
  inset('i-headed-back', through([40, 0], [0, 0]), 6, { tail: TRIANGLE }),
  inset('i-headed-thin', straight(40), 1, { tail: TRIANGLE }),
  inset('i-arrow', straight(70), 6, { tail: end('arrow') }),
  inset('i-stealth', straight(70), 6, { tail: end('stealth') }),
  inset('i-dashed', straight(100), 4, { dash: 'dash' }),
  inset('i-dashed-headed', straight(110), 4, { dash: 'dash', head: TRIANGLE, tail: TRIANGLE }),
  inset('i-dashed-square', straight(90), 4, { dash: 'dash', cap: 'sq' }),
  inset('i-square', straight(40), 6, { cap: 'sq' }),
  inset('i-round', straight(40), 6, { cap: 'rnd' }),
  inset('i-dots', straight(60), 4, { dash: 'sysDot', cap: 'rnd' }),
  inset('i-bent', through([0, 0], [40, 0], [40, 30]), 6),
  inset('i-bent-back', through([40, 30], [40, 0], [0, 0]), 6),
  inset('i-bent-mitre', through([40, 30], [40, 0], [0, 0]), 6, { join: 'miter' }),
  inset('i-bent-bevel', through([40, 30], [40, 0], [0, 0]), 6, { join: 'bevel' }),
  inset('i-sharp', through([0, 0], [60, 0], [10, 25]), 6),
  inset('i-sharp-back', through([10, 25], [60, 0], [0, 0]), 6),
  inset('i-sharp-round', through([10, 25], [60, 0], [0, 0]), 6, { cap: 'rnd' }),
  inset('i-elbow', through([0, 0], [30, 0], [30, 60], [70, 60]), 6),
  // No dash of these ends on a corner, which only a sum's noise would put on one side of it.
  inset('i-elbow-dashed', through([0, 0], [40, 0], [40, 70], [100, 70]), 2, { dash: 'dash' }),
  inset('i-zero', straight(40), 0),
  inset('i-flipped', straight(40), 6, { flips: ['h'] }),
  inset('i-upended', straight(40), 6, { flips: ['v'] }),
  inset('i-slanted-flipped', { kind: 'line', to: [40, 13] }, 4, { flips: ['h'] }),
  inset('i-slanted-upended', { kind: 'line', to: [40, 13] }, 4, { flips: ['v'] }),
  inset('i-slanted-both', { kind: 'line', to: [40, 13] }, 4, { flips: ['h', 'v'] }),
  inset('i-bent-flipped', through([0, 0], [40, 0], [40, 30]), 6, { flips: ['h'] }),
  inset('i-headed-upended', { kind: 'line', to: [40, 13] }, 3, { flips: ['v'], tail: TRIANGLE }),
  inset('i-turned', straight(40), 6, { turn: 30 }),
  inset('i-turned-between', straight(40), 3, { turn: 30, off: [0.25, 0.5] }),
  inset('i-turned-uneven', straight(40), 2.4, { turn: 30, off: [0.25, 0.5] }),
  inset('i-turned-upended', straight(40), 5, { flips: ['v'], turn: 30 }),
  inset('i-bent-turned', through(...ELBOW), 3, { turn: 90 }),
  inset('i-bent-turned-flipped', through(...ELBOW), 4, { flips: ['h'], turn: 210 }),

  ...([4, 3] as const).flatMap((w) => [
    loops(`l-box-${String(w)}`, 'side', [PLATE], w),
    loops(`l-box-back-${String(w)}`, 'side', [PLATE.toReversed()], w),
    loops(`l-notched-${String(w)}`, 'side', [NOTCHED], w),
    loops(`l-notched-back-${String(w)}`, 'side', [NOTCHED.toReversed()], w),
  ]),
  loops('l-eight', 'side', [EIGHT], 4),
  loops('l-two-ways', 'side', [PLATE, PLATE_BESIDE.toReversed()], 4),
  loops('l-dashed', 'side', [PLATE], 5, { dash: 'dash' }),
  loops('l-dashed-back', 'side', [PLATE.toReversed()], 5, { dash: 'dash' }),
  loops('l-notched-dots', 'side', [NOTCHED.toReversed()], 4, { dash: 'sysDot', cap: 'rnd' }),
  loops('l-sail-mitre', 'side', [SAIL.toReversed()], 4, { join: 'miter' }),
  loops('l-sail-bevel', 'side', [SAIL.toReversed()], 4, { join: 'bevel' }),
  loops('l-notched-turned', 'side', [NOTCHED], 4, { turn: 30 }),
  // A pen wider than its outline is painted past the other side of it, with what it goes round
  // twice left out.
  loops('l-box-wide', 'side', [PLATE], 20),
  loops('l-box-wider', 'side', [PLATE], 42),
  loops('l-notched-wide', 'side', [NOTCHED], 12),
  loops('l-sail-wide', 'side', [SAIL], 18),

  ...OFFSETS.flatMap((off, i) => [
    loops(`l-thin-${String(i)}`, 'grown', [PLATE], 1, { off }),
    loops(`l-thinner-${String(i)}`, 'grown', [PLATE], 0.5, { off }),
  ]),
  loops('l-thinnest', 'grown', [PLATE], 0.25),
  loops('l-zero', 'grown', [PLATE], 0),
  loops('l-notched-thin', 'grown', [NOTCHED], 1),
  loops('l-sail', 'grown', [SAIL], 4),
  loops('l-sail-back', 'grown', [SAIL.toReversed()], 3),
  loops('l-stone', 'grown', [STONE], 4),
  loops('l-stone-back', 'grown', [STONE.toReversed()], 3),
  loops('l-two', 'grown', [PLATE, PLATE_BESIDE], 4),
  loops('l-two-paths', 'grown', [PLATE, PLATE_BESIDE], 4, { apart: true }),
  ...OFFSETS.slice(1).flatMap((off, i) => [
    loops(`l-sail-${String(i + 1)}`, 'grown', [SAIL], 4, { off }),
    loops(`l-stone-${String(i + 1)}`, 'grown', [STONE], 3, { off }),
  ]),
  loops('l-turned-4', 'grown', [PLATE], 4, { turn: 30 }),
  loops('l-turned-3', 'grown', [PLATE], 3, { turn: 30 }),
  loops('l-turned-between', 'grown', [PLATE], 3, { turn: 30, off: [0.25, 0.5] }),
  loops('l-turned-thin', 'grown', [PLATE], 0.5, { turn: 30, off: [0.5, 0.25] }),
  loops('l-turned-uneven', 'grown', [PLATE], 3.6, { turn: 30, off: [0.25, 0.5] }),
  loops('l-turned-quarter', 'grown', [PLATE], 3, { turn: 90 }),
  loops('l-turned-sail', 'grown', [SAIL], 4, { turn: 200, flips: ['h'] }),
  loops('l-returned', 'grown', [[...PLATE, [0, 0]]], 4),
  loops('l-in-five', 'grown', [PLATE_IN_FIVE], 4),
  loops('l-twice-round', 'grown', [TWICE_ROUND], 3),
  probe('i-doubled', 'doubled', through([0, 0], [40, 0], [0, 0]), 6, { algn: 'in' }),
  probe('i-doubled-upright', 'doubled', through([0, 0], [0, 40], [0, 0]), 5, { algn: 'in' }),
  probe('i-doubled-slanted', 'doubled', through([0, 0], [40, 13], [0, 0]), 6, { algn: 'in' }),
  loops('l-doubled', 'doubled', [THERE_AND_BACK], 4),
  loops('l-doubled-slanted', 'doubled', [THERE_AND_BACK_ASLANT], 4),
  loops('l-set-in', 'grown', [PLATE_SET_IN], 4),
  loops('l-flat', 'grown', [FLAT], 4),
  loops('l-flat-upright', 'grown', [FLAT_UPRIGHT], 3),
  probe(
    'l-and-a-line',
    'grown',
    { kind: 'points', runs: [{ points: PLATE, closed: true }, BESIDE] },
    4,
    {
      algn: 'in',
    },
  ),

  ...[1, 3, 6, 12].map((w) => bowed(`curve-${String(w)}`, curve('curve'), w)),
  bowed('leaning', curve('leaning'), 4, { off: [0.25, 0.5] }),
  bowed('climbing', curve('climbing'), 5),
  ...(['round', 'bevel', 'miter'] as const).map((join) =>
    bowed(`doubling-${join}`, curve('doubling'), 8, { join }),
  ),
  bowed('swing', SWING, 5),
  bowed('arc', ARC, 6),
  bowed('arc-wide', ARC, 24),
  bowed('curve-round', curve('curve'), 6, { cap: 'rnd' }),
  bowed('curve-square', curve('curve'), 6, { cap: 'sq' }),
  bowed('curve-dashed', curve('curve'), 2, { dash: 'dash' }),
  bowed('arc-dashed-square', ARC, 2, { dash: 'dash', cap: 'sq' }),
  bowed('arc-dots', ARC, 3, { dash: 'sysDot', cap: 'rnd' }),
  bowed('curve-headed', curve('curve'), 2, { tail: TRIANGLE }),
  bowed('arc-headed', ARC, 2, { head: end('stealth'), tail: end('arrow') }),
  bowed('curve-upended', curve('curve'), 4, { flips: ['v'] }),
  bowed('swing-turned', SWING, 4, { turn: 90 }),
  ...[0.5, 1, 4, 9].map((w) => bowed(`oval-${String(w)}`, OVAL, w)),
  bowed('oval-small', { kind: 'oval', width: 12, height: 8 }, 2),
  bowed('oval-between', OVAL, 3, { off: [0.25, 0.5] }),
  bowed('oval-dashed', OVAL, 3, { dash: 'dash' }),
  bowed('oval-dots', OVAL, 3, { dash: 'sysDot', cap: 'rnd' }),
  bowed('oval-aslant', OVAL, 4, { turn: 30 }),
  ...[1, 3, 8].map((w) => bowed(`rounded-${String(w)}`, ROUNDED, w)),
  bowed('rounded-miter', ROUNDED, 6, { join: 'miter' }),
  bowed('rounded-dashed', ROUNDED, 2, { dash: 'dash' }),
  bowed('rounded-turned', ROUNDED, 3, { turn: 270 }),
  // The middle of an S lies half way between its ends, and so between two sixteenths as often as not.
  ...[15, 30, 50, 75, 110, 160, 200, 250, 290, 320].map((turn) =>
    probe(`b-aslant-${String(turn)}`, 'steps', curve('curve'), 4, { algn: 'in', turn }),
  ),

  ...[3, 10, 24].flatMap((w) => [8.1, 8.12, -8.1, -8.12].map((by) => turning(by, w, 'round'))),
  ...(['bevel', 'miter'] as const).flatMap((join) => [4, -4].map((by) => turning(by, 10, join))),

  framed('box', FRAME, 4),
  framed('box-square', FRAME, 4, { cap: 'sq' }),
  framed('box-round', FRAME, 4, { cap: 'rnd' }),
  framed('box-dots', FRAME, 4, { cap: 'rnd', dash: 'sysDot' }),
  framed('box-inset', FRAME, 4, { algn: 'in' }),
  framed('box-thin', FRAME, 1),
  framed('box-uneven', { kind: 'box', width: 61.5, height: 41.25 }, 3),
  framed('box-flipped', FRAME, 4, { flips: ['h'] }),
  framed('box-upended', FRAME, 4, { flips: ['v'] }),
  framed('box-turned', FRAME, 4, { turn: 90 }),
  framed('box-aslant', FRAME, 4, { turn: 30 }),
  framed('back', around(...PLATE.toReversed()), 4),
  framed('begun-low', around(...PLATE.slice(2), ...PLATE.slice(0, 2)), 4),
  framed('begun-midway', around([25, 0], ...PLATE.slice(1), [0, 0]), 4),
  framed('triangle', around([30, 0], [60, 40], [0, 40]), 4),
  framed('triangle-back', around([30, 0], [0, 40], [60, 40]), 4),
  framed('triangle-upended', around([30, 40], [0, 0], [60, 0]), 4),
  framed('triangle-sharp', around([5, 0], [10, 60], [0, 60]), 4),
  framed('stone', around(...STONE), 3),
  framed('footed', footed(20), 4),
  framed('footed-narrow', footed(3), 4),
  framed(
    'headed-narrow',
    around([0, 0], [28, 0], [28, 20], [32, 20], [32, 0], [60, 0], [60, 40], [0, 40]),
    6,
  ),
  framed('eight', around(...EIGHT), 4),
  framed('frame', rings(false, MAT, OPENING.toReversed()), 4),
  framed('frame-one-way', rings(false, MAT, OPENING), 4),
  framed('slotted', rings(false, MAT, box(30, 3, 20)), 4),
  framed('two', rings(false, PLATE, PLATE_BESIDE), 4),
  framed('two-paths', rings(true, PLATE_BESIDE, PLATE), 4),
  framed('near', rings(false, PLATE, box(50, 30, 53, 0)), 4),
  framed('near-paths', rings(true, PLATE, box(50, 30, 53, 0)), 4),
  framed('overlapping', rings(false, PLATE, box(50, 30, 28, 11)), 4),
  framed('overlapping-paths', rings(true, PLATE, box(50, 30, 28, 11)), 4),
  framed(
    'with-a-line',
    {
      kind: 'points',
      runs: [
        { points: PLATE, closed: true },
        {
          points: [
            [20, 14],
            [80, 14],
          ],
        },
      ],
    },
    4,
  ),
  framed('flat', flat({ points: PLATE, closed: true }), 4),
  framed('flat-line', flat({ points: ELBOW }), 4),
  framed('oval', { kind: 'oval', width: 60, height: 40 }, 4),
  framed('rounded', { kind: 'rounded', width: 60, height: 40 }, 4),
  framed('open', through([0, 0], [60, 0], [60, 40]), 4),
  framed('open-headed', through([0, 0], [60, 0], [60, 40]), 4, { tail: TRIANGLE }),

  least('gaps', [0, 0.5], 8),
  least('gaps-square', [0, 0.5], 8, { cap: 'sq' }),
  least('unparted', [0.5, 0], 8),
  least('under-least', [0.0005, 0.5], 8),
  least('over-least', [0.002, 0.5], 8),
  least('dots', [0, 0], 6, { cap: 'rnd' }),
  least('unparted-dots', [1, 0], 6, { cap: 'rnd' }),
  least('inset', [0, 0.5], 4, { algn: 'in' }),
  least('inset-unparted', [0.5, 0], 4, { algn: 'in' }),
  least('headed', [0, 0.5], 8, { tail: TRIANGLE }),

  ...[-95, -110, -130, -150, -170].map((by) => rounding(by, 30)),
  rounding(-120, 16),
];

/* -------------------------------------------------------------------------- */
/* the markup                                                                 */
/* -------------------------------------------------------------------------- */

const emu = (points: number): string => String(Math.round(points * EMU_PER_POINT));

/** How far a track reaches from the shape's corner. */
export function extentOf(track: Track): Point {
  if ('width' in track) return [track.width, track.height];
  if (track.kind !== 'points') return track.to;
  const all = track.runs.flatMap(({ points }) => points);
  return [Math.max(...all.map(([x]) => x)), Math.max(...all.map(([, y]) => y))];
}

const PRESETS = {
  line: 'line',
  arc: 'arc',
  oval: 'ellipse',
  box: 'rect',
  rounded: 'roundRect',
  elbow: 'bentConnector3',
  swing: 'curvedConnector3',
};

/** `fill` is what the paths of a `custGeom` say of theirs. */
function geometryXml(track: Track, fill: string): string {
  if (track.kind !== 'points' && track.kind !== 'curve') {
    return `<a:prstGeom prst="${PRESETS[track.kind]}"><a:avLst/></a:prstGeom>`;
  }
  const [width, height] = extentOf(track);
  const states = track.kind === 'curve' || track.sized === true;
  const size = states ? ` w="${emu(width)}" h="${emu(height)}"` : '';
  const point = ([x, y]: Point): string => `<a:pt x="${emu(x)}" y="${emu(y)}"/>`;
  const custom = (paths: string): string =>
    '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/>' +
    `<a:pathLst>${paths}</a:pathLst></a:custGeom>`;
  if (track.kind === 'curve') {
    const curve = [...track.by, track.to].map(point).join('');
    const d = `<a:moveTo>${point([0, 0])}</a:moveTo><a:cubicBezTo>${curve}</a:cubicBezTo>`;
    return custom(`<a:path${size}${fill}>${d}</a:path>`);
  }
  const runs = track.runs.map(
    ({ points, closed }) =>
      points
        .map((at, i) => {
          const tag = i === 0 ? 'moveTo' : 'lnTo';
          return `<a:${tag}>${point(at)}</a:${tag}>`;
        })
        .join('') + (closed === true ? '<a:close/>' : ''),
  );
  const paths = (track.apart === true ? runs : [runs.join('')])
    .map((d, i) => {
      const own = track.apart === true ? track.runs[i] : undefined;
      const says =
        (own?.unstroked === true ? ' stroke="0"' : '') +
        (own?.flat === true ? ' extrusionOk="0"' : '');
      return `<a:path${size}${fill}${says}>${d}</a:path>`;
    })
    .join('');
  return custom(paths);
}

const dashXml = (dash: NonNullable<Probe['dash']>): string => {
  if (typeof dash === 'string') return `<a:prstDash val="${dash}"/>`;
  const [on, off] = dash.map((pens) => String(Math.round(pens * 100000)));
  return `<a:custDash><a:ds d="${String(on)}" sp="${String(off)}"/></a:custDash>`;
};

/** The relationship a slide has to the image of its pictures. */
export const IMAGE_REL = 'rId2';

/** A probe's shape with its corner at `at`, in points. */
export function shapeXml(one: Probe, id: number, at: Point, color: string): string {
  const [cx, cy] = extentOf(one.track);
  const ending = (tag: string, of: End | undefined): string =>
    of === undefined ? '' : `<a:${tag} type="${of.type}" w="${of.w}" len="${of.len}"/>`;
  const turned = one.turn === undefined ? '' : ` rot="${String(one.turn * 60000)}"`;
  const flips = (one.flips ?? []).map((axis) => ` flip${axis.toUpperCase()}="1"`).join('');
  const attrs =
    (one.cap === undefined ? '' : ` cap="${one.cap}"`) +
    (one.cmpd === undefined ? '' : ` cmpd="${one.cmpd}"`) +
    (one.algn === undefined ? '' : ` algn="${one.algn}"`);
  const ink =
    one.alpha === undefined
      ? `<a:srgbClr val="${color}"/>`
      : `<a:srgbClr val="${color}"><a:alpha val="${String(one.alpha * 1000)}"/></a:srgbClr>`;
  const named = `<p:cNvPr id="${String(id)}" name="${one.id}"/>`;
  const isPicture = one.on === 'picture';
  const [tag, head] = isPicture
    ? [
        'pic',
        `<p:nvPicPr>${named}<p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill>` +
          `<a:blip r:embed="${IMAGE_REL}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>`,
      ]
    : ['sp', `<p:nvSpPr>${named}<p:cNvSpPr/><p:nvPr/></p:nvSpPr>`];
  return (
    `<p:${tag}>${head}` +
    `<p:spPr><a:xfrm${turned}${flips}><a:off x="${emu(at[0])}" y="${emu(at[1])}"/>` +
    `<a:ext cx="${emu(cx)}" cy="${emu(cy)}"/></a:xfrm>` +
    geometryXml(one.track, isPicture ? '' : ' fill="none"') +
    `${isPicture ? '' : '<a:noFill/>'}<a:ln w="${emu(one.w)}"${attrs}><a:solidFill>${ink}</a:solidFill>` +
    (one.dash === undefined ? '' : dashXml(one.dash)) +
    (one.join === undefined
      ? ''
      : one.join === 'miter'
        ? '<a:miter lim="800000"/>'
        : `<a:${one.join}/>`) +
    `${ending('headEnd', one.head)}${ending('tailEnd', one.tail)}</a:ln></p:spPr></p:${tag}>`
  );
}

/* -------------------------------------------------------------------------- */
/* the slides                                                                 */
/* -------------------------------------------------------------------------- */

const COLUMNS = 4;
const ROWS = 3;

export interface Placing {
  readonly probe: Probe;
  readonly at: Point;
  /** `RRGGBB`, and no other probe's but where a picture is read. */
  readonly color: string;
}

/** The probes a slide at a time, each far enough from its neighbours that no two heads meet. */
export function slidesOf(probes: readonly Probe[]): readonly (readonly Placing[])[] {
  const colored = probes.filter((one) => !isPictured(one));
  const placed = probes.map((one, i): Placing => {
    const slot = i % (COLUMNS * ROWS);
    const own = 0x101010 + colored.indexOf(one) * 0x010203;
    const [x, y] = one.off ?? [0, 0];
    return {
      probe: one,
      at: [50 + (slot % COLUMNS) * 230 + x, 50 + Math.floor(slot / COLUMNS) * 180 + y],
      color: isPictured(one) ? '000000' : own.toString(16).padStart(6, '0').toUpperCase(),
    };
  });
  return Array.from({ length: Math.ceil(placed.length / (COLUMNS * ROWS)) }, (_, k) =>
    placed.slice(k * COLUMNS * ROWS, (k + 1) * COLUMNS * ROWS),
  );
}
