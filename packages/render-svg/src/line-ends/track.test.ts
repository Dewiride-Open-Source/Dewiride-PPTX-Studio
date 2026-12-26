/**
 * A run walked along, turned round and cut short, judged by the browser's own arithmetic on the
 * same path; ADR 0071.
 */

import type { PathSegment, Point } from '@pptx-studio/geometry';
import { describe, expect, it } from 'vitest';

import { bendsLittle, halvedUntil, turn } from '../../../../tools/ground-truth/lib/raster.js';

import { apartFromEnds } from './dashes.js';
import type { InPixels } from './round.js';
import {
  apart,
  chordsAlong,
  dataOf,
  endOf,
  headingOf,
  leave,
  lengthOf,
  reversed,
  stretchesOf,
  trackAlong,
  trackData,
  tracksOf,
  type Step,
  type Stretch,
  type Track,
} from './track.js';

const at = (x: number, y: number): Point => ({ x: x * 1000, y: y * 1000 });
const lineTo = (to: Point): Step => ({ kind: 'line', to });

/** The widest radius of any run here, in the units the runs are written in. */
const WIDEST = 50_000;
/** A browser draws an arc by cubics of a quarter turn, which are within 0.00028 of its radius. */
const WITHIN = 0.0003 * WIDEST;

const START = at(10, 20);
const run = (...steps: Step[]): Track => ({ start: START, steps, closed: false });

/** Pixels so many units across and down. */
const pixelsOf =
  (across: number, down = across): InPixels =>
  ({ x, y }) => ({ x: x / across, y: y / down });
/** So fine that a run's chords are as good as the run. */
const FINE = pixelsOf(10);

type Arc = Extract<Step, { readonly kind: 'arc' }>;
const arc = (from: Point, to: Point, rx: number, flags: Partial<Arc> = {}): Arc => ({
  kind: 'arc',
  from,
  to,
  rx: rx * 1000,
  ry: rx * 1000,
  largeArc: false,
  sweep: false,
  ...flags,
});

const RUNS: readonly (readonly [string, Track])[] = [
  ['a line', run(lineTo(at(90, 50)))],
  ['a quad', run({ kind: 'quad', c1: at(60, -30), to: at(90, 50) })],
  ['a cubic', run({ kind: 'cubic', c1: at(60, -40), c2: at(40, 110), to: at(90, 50) })],
  ['a small arc to the right', run(arc(START, at(50, 30), 30, { sweep: true }))],
  ['a small arc to the left', run(arc(START, at(50, 30), 30))],
  ['a large arc to the right', run(arc(START, at(40, 20), 30, { largeArc: true, sweep: true }))],
  ['a large arc to the left', run(arc(START, at(40, 20), 30, { largeArc: true }))],
  ['an arc of an ellipse', run(arc(START, at(70, 50), 50, { ry: 25_000, sweep: true }))],
  // Its chord comes out wider than the circle, as a preset's own rounding leaves it.
  ['half a turn', run(arc(START, at(70, 20), 30 * (1 - 1e-9), { sweep: true }))],
  ['an arc of no width', run(arc(START, at(70, 50), 0, { ry: 25_000 }))],
  ['an arc of no height', run(arc(START, at(70, 50), 50, { ry: 0 }))],
  ['an arc that goes nowhere, and a line', run(arc(START, START, 30), lineTo(at(60, 20)))],
  [
    'a line, a curve, an arc and a line',
    run(
      lineTo(at(30, 20)),
      { kind: 'quad', c1: at(50, 20), to: at(50, 40) },
      arc(at(50, 40), at(80, 70), 30, { sweep: true }),
      lineTo(at(80, 95)),
    ),
  ],
];

/** A path as the browser reads it. */
function browsers(d: string): SVGPathElement {
  const path = document.createElementNS('http://www.w3.org/2000/svg', 'path');
  path.setAttribute('d', d);
  return path;
}

const gap = (one: Point, other: Point): number => apart(one, other);
const FRACTIONS = Array.from({ length: 33 }, (_, i) => i / 32);

/** How far two paths are from each other at most, from a length along each on to its end. */
function furthest(one: SVGPathElement, other: SVGPathElement, from = 0): number {
  const [length, rest] = [one.getTotalLength(), other.getTotalLength()];
  const apartAt = (t: number): number =>
    gap(one.getPointAtLength(from + (length - from) * t), other.getPointAtLength(rest * t));
  return Math.max(...FRACTIONS.map(apartAt));
}

describe('the runs of a path', () => {
  const segments: readonly PathSegment[] = [
    { kind: 'move', to: at(0, 0) },
    { kind: 'move', to: at(1, 1) },
    lineTo(at(5, 1)),
    lineTo(at(5, 5)),
    { kind: 'close' },
    lineTo(at(9, 9)),
    { kind: 'move', to: at(20, 0) },
    { kind: 'close' },
    { kind: 'move', to: at(30, 0) },
    lineTo(at(35, 0)),
    { kind: 'move', to: at(40, 0) },
  ];

  it('are what is drawn between its moves and its closes, and none that draws nothing', () => {
    expect(tracksOf(segments)).toEqual([
      { start: at(1, 1), steps: [lineTo(at(5, 1)), lineTo(at(5, 5))], closed: true },
      // After a close a path goes on from where the closed run began.
      { start: at(1, 1), steps: [lineTo(at(9, 9))], closed: false },
      { start: at(30, 0), steps: [lineTo(at(35, 0))], closed: false },
    ]);
    expect(tracksOf([])).toEqual([]);
  });

  it('are written as the paths they came from', () => {
    expect(tracksOf(segments).map(trackData)).toEqual([
      'M1000 1000L5000 1000L5000 5000Z',
      'M1000 1000L9000 9000',
      'M30000 0L35000 0',
    ]);
    expect(dataOf([at(1, 2), at(3, 4), at(5, 6)])).toBe('M1000 2000L3000 4000L5000 6000');
    expect(dataOf([])).toBe('');
  });

  it('may be made of the corners of a line', () => {
    const corners = [at(1, 2), at(3, 4), at(5, 6)] as const;
    expect(trackData(trackAlong(corners, false))).toBe(dataOf(corners));
    expect(trackData(trackAlong(corners, true))).toBe(`${dataOf(corners)}Z`);
  });
});

describe('a run', () => {
  it.each(RUNS)('of %s is as long by its corners as in the browser', (_, track) => {
    const length = browsers(trackData(track)).getTotalLength();
    // PowerPoint's cubics are 0.00014 longer than their circle, and a browser's arc 0.00008 shorter.
    expect(Math.abs(lengthOf(chordsAlong(track, FINE)) / length - 1)).toBeLessThan(3e-4);
  });

  it.each(RUNS)('of %s has every one of its corners on the line', (_, track) => {
    const path = browsers(trackData(track));
    const corners = chordsAlong(track, FINE);
    expect(corners[0]).toEqual(track.start);
    expect(corners.at(-1)).toEqual(endOf(track));
    const length = lengthOf(corners);
    let along = 0;
    for (const [i, corner] of corners.entries()) {
      along += gap(corners[i - 1] ?? corner, corner);
      const there = path.getPointAtLength((along / length) * path.getTotalLength());
      expect(gap(there, corner)).toBeLessThan(WITHIN);
    }
  });

  it.each(RUNS)('of %s runs through the same points the other way', (_, track) => {
    const [there, back] = [track, reversed(track)].map((one) => browsers(trackData(one)));
    if (there === undefined || back === undefined) throw new Error('no path');
    const length = there.getTotalLength();
    for (const t of FRACTIONS) {
      const [one, other] = [
        there.getPointAtLength(length * t),
        back.getPointAtLength(length * (1 - t)),
      ];
      expect(gap(one, other)).toBeLessThan(WITHIN);
    }
    expect(reversed(track).start).toEqual(endOf(track));
    expect(endOf(reversed(track))).toEqual(track.start);
    expect(trackData(reversed(reversed(track)))).toBe(trackData(track));
  });

  it.each(RUNS)('of %s sets out as its first step does', (_, track) => {
    const heading = headingOf(track);
    const near = browsers(trackData(track)).getPointAtLength(100);
    const away = gap(track.start, near);
    expect(heading?.x).toBeCloseTo((near.x - track.start.x) / away, 1);
    expect(heading?.y).toBeCloseTo((near.y - track.start.y) / away, 1);
    expect(Math.hypot(heading?.x ?? 0, heading?.y ?? 0)).toBeCloseTo(1, 12);
  });

  it('sets out as the first step that goes anywhere, and nowhere if none does', () => {
    expect(headingOf(run(lineTo(START), lineTo(at(10, 5))))).toEqual({ x: 0, y: -1 });
    expect(headingOf(run(lineTo(START), lineTo(START)))).toBeNull();
    expect(headingOf(run())).toBeNull();
  });

  it('has no corner twice in a row, nor one an EMU from the last', () => {
    for (const off of [0.5, 1]) {
      const near = { x: START.x + off, y: START.y };
      expect(chordsAlong(run(lineTo(START), lineTo(near), lineTo(at(30, 20))), FINE)).toEqual([
        START,
        at(30, 20),
      ]);
    }
    expect(lengthOf([START])).toBe(0);
    expect(lengthOf([])).toBe(0);
  });
});

describe('the chords a run is drawn as', () => {
  /** Pixels that are not as tall as wide. */
  const PIXELS = pixelsOf(1000, 800);
  /** The export's own chords, with nothing kept but where they are. */
  const unkept = halvedUntil(bendsLittle, (v) => v);
  type Corner = readonly [x: number, y: number];
  const inPixels = (point: Point): Corner => {
    const { x, y } = PIXELS(point);
    return [x, y];
  };

  /** Holds two lines to the same corners, but for what arithmetic leaves. */
  const expectSame = (ours: readonly Corner[], theirs: readonly Corner[]): void => {
    expect(ours).toHaveLength(theirs.length);
    for (const [i, [x, y]] of ours.entries()) {
      const [u, v] = theirs[i] ?? [NaN, NaN];
      expect(Math.hypot(x - u, y - v)).toBeLessThan(1e-6);
    }
  };

  /** How far a point is from a line by its corners. */
  const offFrom = (line: readonly Point[], { x, y }: Point): number =>
    Math.min(
      ...line.slice(1).map((to, i) => {
        const from = line[i] ?? to;
        const [dx, dy] = [to.x - from.x, to.y - from.y];
        const along = ((x - from.x) * dx + (y - from.y) * dy) / (dx * dx + dy * dy);
        const t = Math.min(1, Math.max(0, along));
        return gap({ x: from.x + dx * t, y: from.y + dy * t }, { x, y });
      }),
    );

  it.each(RUNS)('begin and end with %s, meet on it and lie near it', (_, track) => {
    const path = browsers(trackData(track));
    const fine = Array.from({ length: 4097 }, (_, i) =>
      path.getPointAtLength((path.getTotalLength() * i) / 4096),
    );
    const chords = chordsAlong(track, PIXELS);
    expect(chords[0]).toEqual(track.start);
    expect(chords.at(-1)).toEqual(endOf(track));
    for (const corner of chords) expect(offFrom(fine, corner)).toBeLessThan(WITHIN);
    // A cubic that bends so far at its control points is three quarters of that from its chord.
    const near = (3 / 16) * Math.hypot(1000, 800) + WITHIN;
    for (const corner of fine) expect(offFrom(chords, corner)).toBeLessThan(near);
  });

  it('are where PowerPoint cuts a cubic, a quad as the cubic it is', () => {
    const [c1, c2, to] = [at(60, -40), at(40, 110), at(90, 50)];
    const cubic = chordsAlong(run({ kind: 'cubic', c1, c2, to }), PIXELS);
    const [a, b, c, d] = [inPixels(START), inPixels(c1), inPixels(c2), inPixels(to)];
    const cut = unkept([a, b, c, d]);
    expect(cut.length).toBeGreaterThan(8);
    expectSame(cubic.slice(1).map(inPixels), cut);

    const third = (end: Corner): Corner => [(end[0] + 2 * b[0]) / 3, (end[1] + 2 * b[1]) / 3];
    const quad = chordsAlong(run({ kind: 'quad', c1, to }), PIXELS);
    expectSame(quad.slice(1).map(inPixels), unkept([a, third(a), third(d), d]));
  });

  it('are one where a curve bends a quarter of a pixel, and two where it bends more', () => {
    const [c1, c2, to] = [at(0.5, 0), at(0.75, 0.25), at(0.75, 0.75)];
    const curve: Track = { start: at(0, 0), steps: [{ kind: 'cubic', c1, c2, to }], closed: false };
    for (const [across, chords] of [
      [1000, 1],
      [999, 2],
    ] as const) {
      const corner = ({ x, y }: Point): Corner => [x / across, y / across];
      expect(chordsAlong(curve, pixelsOf(across))).toHaveLength(1 + chords);
      expect(unkept([[0, 0], corner(c1), corner(c2), corner(to)])).toHaveLength(chords);
    }
  });

  it('are where PowerPoint cuts an arc, each quarter a cubic of its own', () => {
    const centre = { x: START.x + 30_000, y: START.y };
    const half = chordsAlong(run(arc(START, at(70, 20), 30, { sweep: true })), pixelsOf(500));
    const cut = turn([centre.x / 500, centre.y / 500], 60, [Math.PI, Math.PI], (v) => v, unkept);
    expect(half).toHaveLength(33);
    expectSame(
      half.map(({ x, y }): Corner => [x / 500, y / 500]),
      cut,
    );
  });

  const S: Step = { kind: 'cubic', c1: at(60, -40), c2: at(40, 110), to: at(90, 50) };

  it('are cut by how far it bends across and down the slide, not the shape', () => {
    const [cos, sin] = [Math.cos(0.5), Math.sin(0.5)];
    const turned = ({ x, y }: Point): Point => ({ x: x * cos - y * sin, y: x * sin + y * cos });
    const chords = chordsAlong(run(S), (step) => PIXELS(turned(step)));
    const { c1, c2, to } = S;
    const onSlide: Track = {
      start: turned(START),
      steps: [{ ...S, c1: turned(c1), c2: turned(c2), to: turned(to) }],
      closed: false,
    };
    expectSame(
      chords.map((corner) => inPixels(turned(corner))),
      chordsAlong(onSlide, PIXELS).map(inPixels),
    );
    expect(chords).not.toHaveLength(chordsAlong(run(S), PIXELS).length);
  });

  it('are those of a run put elsewhere where its points are', () => {
    const wider = ({ x, y }: Point): Point => ({ x: 2 * x - 500, y: y + 300 });
    const round = arc(at(90, 50), at(150, 80), 50, { ry: 25_000, sweep: true });
    const { c1, c2, to } = S;
    const elsewhere: Track = {
      start: wider(START),
      steps: [
        { ...S, c1: wider(c1), c2: wider(c2), to: wider(to) },
        { ...round, from: wider(round.from), to: wider(round.to), rx: 100_000 },
        lineTo(wider(at(5, 5))),
      ],
      closed: false,
    };
    const track = run(S, round, lineTo(at(5, 5)));
    const chords = chordsAlong(track, PIXELS, wider);
    expectSame(chords.map(inPixels), chordsAlong(elsewhere, PIXELS).map(inPixels));
    expect(chords.length).toBeGreaterThan(chordsAlong(track, PIXELS).length);
  });

  it('are no more than a thousand and twenty-four of one curve, however far that goes', () => {
    const far = (x: number): Point => ({ x, y: 0 });
    const endless: Step = { kind: 'cubic', c1: far(1e20), c2: far(-1e20), to: far(1e20) };
    expect(chordsAlong(run(endless), PIXELS)).toHaveLength(1 + 1024);
  });
});

describe('where a run leaves the circle about its start', () => {
  /**
   * Each run with a reach it gets out of: past a corner, past half a turn, and a little way along.
   */
  const cases = RUNS.flatMap(([name, track]) => {
    const path = browsers(trackData(track));
    const length = path.getTotalLength();
    const most = Math.max(
      ...FRACTIONS.map((t) => gap(track.start, path.getPointAtLength(length * t))),
    );
    return [0.1, 0.45, 0.9].map((part) => [name, part, track, most * part] as const);
  });

  it.each(cases)('in %s, %d of the way out', (_, _part, track, reach) => {
    const out = leave(track, reach);
    if (out === null) throw new Error('it never leaves');
    expect(gap(track.start, out.at)).toBeCloseTo(reach, 3);
    // What is left is the rest of the line, from there to its end.
    const whole = browsers(trackData(track));
    const rest = browsers(trackData({ start: out.at, steps: out.rest, closed: false }));
    const gone = whole.getTotalLength() - rest.getTotalLength();
    expect(furthest(whole, rest, gone)).toBeLessThan(2 * WITHIN);
    // Up to there it has never been out.
    const before = FRACTIONS.map((t) => whole.getPointAtLength(gone * t));
    for (const point of before) {
      expect(gap(track.start, point)).toBeLessThan(reach + 2 * WITHIN);
    }
  });

  it('is found on the far side of an arc that is hardly out there, and not for long', () => {
    // Its far side is 60 from its start, and it is out of this for two degrees of its three hundred.
    const large = run(arc(START, at(40, 20), 30, { largeArc: true, sweep: true }));
    const out = leave(large, 59_997);
    expect(gap(START, out?.at ?? START)).toBeCloseTo(59_997, 3);
    expect(leave(large, 60_001)).toBeNull();
  });

  it('is nowhere for one that never gets out, however long it is', () => {
    const length = 50_000;
    const slanted = run(lineTo(at(40, 60)));
    expect(leave(slanted, length)).toBeNull();
    expect(leave(slanted, length - 1)).not.toBeNull();
    // Round and back: 40 out at the most, and 160 long.
    const square = run(lineTo(at(38, 20)), lineTo(at(38, 48)), lineTo(at(10, 48)), lineTo(START));
    expect(leave(square, 40_000)).toBeNull();
    expect(leave(square, 39_000)?.at.x).toBeCloseTo(38_000, 6);
  });
});

describe('a stretch of a line', () => {
  const corners = [at(0, 0), at(100, 0), at(100, 100), at(0, 100)];
  const along = (from: number, to: number, before = 0, after = 0): Stretch => ({
    from: from * 1000,
    to: to * 1000,
    before: before * 1000,
    after: after * 1000,
  });
  const alone = (one: Stretch): readonly Point[] => stretchesOf(corners, [one])[0] ?? [];
  /** To a thousandth, which is what a file is written to. */
  const stretch = (...parts: Parameters<typeof along>): readonly Point[] =>
    alone(along(...parts)).map(({ x, y }) => ({
      x: Math.round(x * 1000) / 1000,
      y: Math.round(y * 1000) / 1000,
    }));

  it('has the corners it goes round, and nothing past one it begins or ends on', () => {
    expect(stretch(20, 60)).toEqual([at(20, 0), at(60, 0)]);
    expect(stretch(50, 150)).toEqual([at(50, 0), at(100, 0), at(100, 50)]);
    expect(stretch(50, 250)).toEqual([at(50, 0), at(100, 0), at(100, 100), at(50, 100)]);
    expect(stretch(0, 300)).toEqual(corners);
    expect(stretch(40, 100)).toEqual([at(40, 0), at(100, 0)]);
    expect(stretch(100, 200)).toEqual([at(100, 0), at(100, 100)]);
    expect(stretch(200, 230)).toEqual([at(100, 100), at(70, 100)]);
    // An EMU from a corner is on it.
    const past = { before: 0, after: 0 };
    expect(alone({ from: 99_999, to: 150_000, ...past })).toHaveLength(2);
    expect(alone({ from: 50_000, to: 100_001, ...past })).toHaveLength(2);
  });

  it('goes straight on past its ends, at a corner too', () => {
    expect(stretch(20, 60, 5, 7)).toEqual([at(15, 0), at(67, 0)]);
    expect(stretch(40, 100, 0, 10)).toEqual([at(40, 0), at(110, 0)]);
    expect(stretch(100, 140, 10)).toEqual([at(100, -10), at(100, 40)]);
    expect(stretch(0, 300, 5, 5)).toEqual([at(-5, 0), at(100, 0), at(100, 100), at(-5, 100)]);
  });

  it('may end where rounding left the line a little short', () => {
    expect(stretch(250, 300 + 1e-7)[1]?.x).toBeCloseTo(0, 3);
    expect(stretch(250, 300 + 1e-7)).toHaveLength(2);
    expect(stretch(300, 300, 5, 5)).toEqual([at(5, 100), at(-5, 100)]);
  });

  it('is what it is alone, however many are read off a line at once', () => {
    const many = [
      ...[along(0, 20), along(20, 20), along(20, 99, 3, 4), along(60, 150), along(100, 100)],
      ...[along(100, 250), along(150, 160, 3), along(290, 300), along(300, 300)],
    ];
    expect(stretchesOf(corners, many)).toEqual(many.map(alone));
    expect(stretchesOf(corners, [])).toEqual([]);
  });

  it('is of all the dashes between the first and the last, where there are any', () => {
    const dash = (from: number): Stretch => ({ from, to: from + 1, before: 0, after: 0 });
    const [one, two, three, four] = [dash(0), dash(3), dash(6), dash(9)];
    for (const few of [[], [one], [one, two]]) {
      expect(apartFromEnds(few)).toEqual({ ends: few, between: null });
    }
    expect(apartFromEnds([one, two, three])).toEqual({ ends: [one, three], between: two });
    const between = { ...two, to: three.to };
    expect(apartFromEnds([one, two, three, four])).toEqual({ ends: [one, four], between });
  });

  it('is nothing of a line that goes nowhere', () => {
    expect(stretchesOf([START], [along(0, 0), along(0, 5)])).toEqual([[], []]);
  });
});
