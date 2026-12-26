/**
 * Experiment C15 - what the border of a picture goes along: which outline a pen draws round a preset,
 * and round what a preset never has, such as a hole narrower than the pen.
 *
 * Every probe is a picture whose border is solid and in a colour of its own, which is how `analyse.ts`
 * finds the outline PowerPoint drew it along. C13 asks where the dashes of one begin.
 */

import { getPreset, presetNames } from '../../../../packages/geometry/dist/index.js';

export const EMU_PER_POINT = 12700;

export type Point = readonly [x: number, y: number];

/** Corners in points from the shape's corner. */
export interface Run {
  readonly points: readonly Point[];
  readonly closed: boolean;
}

export type Track =
  | { readonly kind: 'preset'; readonly name: string }
  | { readonly kind: 'runs'; readonly runs: readonly Run[] }
  /** An `a:arcTo` along the ellipse that fills its shape, from one angle by another, in degrees. */
  | { readonly kind: 'arc'; readonly from: number; readonly by: number };

/** What a probe tells; `models.ts` has the rule each is about, and what else it could be. */
export type Question = 'presets' | 'held' | 'sides' | 'inner' | 'outer' | 'returned' | 'arcs';

export interface Probe {
  readonly id: string;
  readonly asks: Question;
  readonly track: Track;
  /** Points. */
  readonly size: Point;
  readonly w: number;
  /**
   * The way of a side of next to nothing that PowerPoint's arithmetic leaves where an arc brings a run back
   * to its start: its pen turns a corner there. Which presets have one, and at which sizes, is noise.
   */
  readonly leaves?: Point;
}

const SIZE: Point = [80, 90];
const PEN = 20;
const box = (x: number, y: number, width: number, height: number): readonly Point[] => [
  [x, y],
  [x + width, y],
  [x + width, y + height],
  [x, y + height],
];
/** So many corners on a circle, to the right from a little past its right. */
const corners = (count: number, [x, y]: Point, radius: number): readonly Point[] =>
  Array.from({ length: count }, (_, i): Point => {
    const angle = 0.2 + (2 * Math.PI * i) / count;
    return [x + radius * Math.cos(angle), y + radius * Math.sin(angle)];
  });
const closed = (...points: Point[]): Run => ({ points, closed: true });
const open = (...points: Point[]): Run => ({ points, closed: false });
const PLATE = closed(...box(0, 0, ...SIZE));
const probe = (id: string, asks: Question, ...runs: Run[]): Probe => ({
  id,
  asks,
  track: { kind: 'runs', runs },
  size: SIZE,
  w: PEN,
});

const holed = (count: number, radius: number): Probe =>
  probe(
    `hole-${String(count)}-${String(radius)}`,
    'inner',
    PLATE,
    closed(...corners(count, [40, 45], radius).toReversed()),
  );
/** A side that comes down, goes back up by so much and sets out for somewhere else. */
const backed = (by: number, name: string, to: Point): Probe =>
  probe(
    `back-${String(by)}-${name}`,
    'inner',
    closed([0, 0], [80, 0], [80, 40], [80, 40 - by], to, [0, 90]),
  );
/** A corner that turns all but right back, by so much to the right or, under none, to the left. */
const sharp = (by: number): Probe =>
  probe(
    `sharp-${String(by)}`,
    'outer',
    closed([0, 0], [80, 0], [80, 40], [80 + by, 20], [60, 90], [0, 90]),
  );
/** A spire whose half angle has so great a cotangent. */
const spire = (slope: number): Probe =>
  probe(`spire-${String(slope)}`, 'outer', closed([40, 0], [40 + 90 / slope, 90], [40, 90]));
/** Rounds of six points across, side by side along the top of a box, outwards or into it. */
const scalloped = (id: string, bulge: 1 | -1): Probe =>
  probe(
    id,
    'inner',
    closed(
      ...[0, 1, 2, 3].flatMap((k) =>
        Array.from({ length: 6 }, (_, i): Point => {
          const angle = (i / 6) * Math.PI;
          return [16 + k * 12 - 6 * Math.cos(angle), -6 * bulge * Math.sin(angle)];
        }),
      ),
      [80, 0],
      [80, 90],
      [0, 90],
      [0, 0],
    ),
  );
/** A line that curls out of a point, to the right or to the left. */
const curled = (id: string, turn: 1 | -1): Probe =>
  probe(
    id,
    'inner',
    open(
      ...Array.from({ length: 30 }, (_, i): Point => {
        const [angle, radius] = [i * 0.35 * turn, 2 + i * 0.5];
        return [40 + radius * Math.cos(angle), 45 + radius * Math.sin(angle)];
      }),
    ),
  );
/** A line along so many corners of a circle that comes back to the first of them, and is not closed. */
const returning = (count: number): Probe => {
  const [first = [0, 0], ...others] = corners(count, [40, 45], 30);
  return probe(`returning-${String(count)}`, 'returned', open(first, ...others, first));
};
const arc = ([width, height]: Point, from: number, by: number): Probe => ({
  id: `arc-${[width, height, from, by].join('-')}`,
  asks: 'arcs',
  track: { kind: 'arc', from, by },
  size: [width, height],
  w: 4,
});

/** The presets with a path that has a border of its own, which one that says it is flat has not. */
const BORDERED = presetNames().filter((name) =>
  getPreset(name)?.pathLst.some(({ stroke, extrusionOk }) => stroke && extrusionOk),
);
const UP: Point = [0, -1];
const DOWN: Point = [0, 1];
/** Every one of them at a size, under a pen. */
const bordered = (
  size: Point,
  w: number,
  leaves: Readonly<Record<string, Point>>,
): readonly Probe[] =>
  BORDERED.map((name): Probe => {
    const way = leaves[name];
    return {
      id: `${name}-${size.join('-')}`,
      asks: 'presets',
      track: { kind: 'preset', name },
      size,
      w,
      ...(way === undefined ? {} : { leaves: way }),
    };
  });

export const PROBES: readonly Probe[] = [
  ...bordered([100, 70], 4, {
    round2SameRect: DOWN,
    round2DiagRect: DOWN,
    snipRoundRect: DOWN,
    flowChartOnlineStorage: UP,
    flowChartMagneticDrum: UP,
    leftCircularArrow: [1, 0.06],
  }),
  ...bordered([60, 90], 6, {
    round2SameRect: DOWN,
    round2DiagRect: DOWN,
    snipRoundRect: DOWN,
    flowChartOnlineStorage: UP,
    flowChartMagneticDrum: UP,
    leftCircularArrow: [-0.73, 0.68],
  }),

  probe('frame', 'held', PLATE, closed(...box(20, 20, 40, 50).toReversed())),
  probe('frame-one-way', 'held', PLATE, closed(...box(20, 20, 40, 50))),
  probe('island', 'held', PLATE, closed(...box(15, 15, 50, 60)), closed(...box(38, 43, 4, 4))),
  probe('overlapping', 'held', closed(...box(0, 0, 60, 60)), closed(...box(14, 14, 60, 60))),
  probe('eight', 'held', closed([0, 0], [80, 80], [80, 0], [0, 80])),
  probe('crossing-itself', 'held', closed([0, 0], [80, 0], [80, 90], [28, 30], [70, 24], [0, 90])),

  probe('notch', 'sides', closed([0, 0], [30, 0], [40, 80], [50, 0], [80, 0], [80, 90], [0, 90])),
  probe('notch-slanted', 'sides', closed([0, 0], [80, 0], [80, 40], [6, 52], [80, 64], [0, 90])),
  probe('needle-in', 'sides', closed([0, 0], [80, 0], [80, 40], [30, 40.1], [80, 40.2], [0, 90])),

  ...[3, 4, 6, 12, 24].flatMap((count) => [holed(count, 3), holed(count, 6)]),
  probe('hole-slot', 'inner', PLATE, closed(...box(20, 42, 40, 5))),
  ...[3, 4, 6, 12].map((count) =>
    probe(`small-${String(count)}`, 'inner', closed(...corners(count, [40, 45], 3.5))),
  ),
  probe('small-box', 'inner', closed(...box(38, 43, 4, 4))),
  probe('small-slot', 'inner', closed(...box(20, 43, 40, 4))),
  ...[0.002, 1, 5, 12].flatMap((by) => [
    backed(by, 'down', [70, 90]),
    backed(by, 'in', [40, 80]),
    backed(by, 'out', [110, 80]),
  ]),
  probe('slit', 'inner', closed([0, 0], [80, 0], [80, 45], [40, 45], [80, 45], [80, 90], [0, 90])),
  probe('spur', 'inner', closed([0, 0], [40, 0], [40, 45], [80, 45], [40, 45], [40, 90], [0, 90])),
  probe(
    'touching',
    'inner',
    closed([40, 0], [80, 45], [50, 45], [80, 45], [40, 90], [0, 45], [30, 45], [0, 45]),
  ),
  probe(
    'bay',
    'inner',
    closed([0, 0], [38, 0], [38, 20], [42, 20], [42, 0], [80, 0], [80, 90], [0, 90]),
  ),
  scalloped('bulging', 1),
  scalloped('scooped', -1),
  curled('curl', 1),
  curled('curl-left', -1),
  probe('hook', 'inner', open([0, 0], [40, 0], [40, 5], [37, 5])),
  probe('stairs', 'inner', open([0, 0], [40, 0], [43, 0], [43, 3], [40, 3], [40, 30])),
  probe('zigzag', 'inner', open([0, 0], [6, 6], [0, 12], [6, 18], [0, 24], [6, 30])),
  probe('back-and-out', 'inner', open([0, 0], [80, 0], [80, 40], [80, 35], [60, 90])),

  ...[0.01, 0.1, 1, 4, -0.01, -0.1, -1, -4].map(sharp),
  ...[5, 15, 40, 400].map(spire),

  ...[3, 4, 12].map(returning),

  ...(
    [
      [110, 110],
      [120, 60],
      [50, 120],
    ] as const
  ).flatMap((size) => [
    arc(size, 0, 120),
    arc(size, 30, 200),
    arc(size, 101, 300),
    arc(size, 200, -135),
    arc(size, 270, -330),
  ]),
];

/* -------------------------------------------------------------------------- */
/* a probe as DrawingML                                                       */
/* -------------------------------------------------------------------------- */

const emu = (points: number): string => String(Math.round(points * EMU_PER_POINT));

/** The angle on its circle, in radians, of where a ray at so many degrees meets an ellipse. */
export function eccentricOf(degrees: number, [width, height]: Point): number {
  const angle = (degrees * Math.PI) / 180;
  const own = Math.atan2(width * Math.sin(angle), height * Math.cos(angle));
  // As many whole turns on as the ray is.
  return own + 2 * Math.PI * Math.round((angle - own) / (2 * Math.PI));
}

export function geometryXml({ track, size }: Probe): string {
  if (track.kind === 'preset') return `<a:prstGeom prst="${track.name}"><a:avLst/></a:prstGeom>`;
  const point = (tag: string, [x, y]: Point): string =>
    `<a:${tag}><a:pt x="${emu(x)}" y="${emu(y)}"/></a:${tag}>`;
  const drawn = (): string => {
    if (track.kind === 'runs') {
      return track.runs
        .map(
          ({ points, closed: isClosed }) =>
            points.map((at, i) => point(i === 0 ? 'moveTo' : 'lnTo', at)).join('') +
            (isClosed ? '<a:close/>' : ''),
        )
        .join('');
    }
    const [rx, ry] = [size[0] / 2, size[1] / 2];
    const angle = eccentricOf(track.from, size);
    const [st, sw] = [track.from, track.by].map((degrees) => String(degrees * 60000));
    return (
      point('moveTo', [rx + rx * Math.cos(angle), ry + ry * Math.sin(angle)]) +
      `<a:arcTo wR="${emu(rx)}" hR="${emu(ry)}" stAng="${String(st)}" swAng="${String(sw)}"/>`
    );
  };
  return (
    '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst>' +
    `<a:path w="${emu(size[0])}" h="${emu(size[1])}">${drawn()}</a:path></a:pathLst></a:custGeom>`
  );
}

/** The relationship a slide has to the image of its pictures. */
export const IMAGE_REL = 'rId2';

/** A probe's picture with its corner at `at`, in points. */
export function pictureXml(one: Probe, id: number, [x, y]: Point, color: string): string {
  return (
    `<p:pic><p:nvPicPr><p:cNvPr id="${String(id)}" name="${one.id}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>` +
    `<p:blipFill><a:blip r:embed="${IMAGE_REL}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
    `<p:spPr><a:xfrm><a:off x="${emu(x)}" y="${emu(y)}"/>` +
    `<a:ext cx="${emu(one.size[0])}" cy="${emu(one.size[1])}"/></a:xfrm>${geometryXml(one)}` +
    `<a:ln w="${emu(one.w)}"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></a:ln></p:spPr></p:pic>`
  );
}

/* -------------------------------------------------------------------------- */
/* the slides                                                                 */
/* -------------------------------------------------------------------------- */

const COLUMNS = 5;
const ROWS = 3;

export interface Placing {
  readonly probe: Probe;
  readonly at: Point;
  /** `RRGGBB`, and no other probe's on its slide. */
  readonly color: string;
}

/** The probes a slide at a time, a border's longest spike away from one another. */
export function slidesOf(probes: readonly Probe[]): readonly (readonly Placing[])[] {
  const placed = probes.map((one, i): Placing => {
    const slot = i % (COLUMNS * ROWS);
    return {
      probe: one,
      at: [50 + (slot % COLUMNS) * 180, 50 + Math.floor(slot / COLUMNS) * 160],
      color: (0x101010 + slot * 0x0a0b0c).toString(16).padStart(6, '0').toUpperCase(),
    };
  });
  return Array.from({ length: Math.ceil(placed.length / (COLUMNS * ROWS)) }, (_, k) =>
    placed.slice(k * COLUMNS * ROWS, (k + 1) * COLUMNS * ROWS),
  );
}
