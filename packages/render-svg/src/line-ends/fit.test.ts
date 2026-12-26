/** What is drawn of a line under its heads, its caps, its dashes and an inset pen; ADR 0071. */

import type { PathSegment, Point } from '@pptx-studio/geometry';
import { resolveLine, type Line, type LineHead } from '@pptx-studio/paint';
import { describe, expect, it } from 'vitest';

import { drawnLine, fitHeads, NO_ENDS, type Ends, type Pen } from './fit.js';
import { apart, trackData, type Step, type Track } from './track.js';

const at = (x: number, y: number): Point => ({ x: x * 1000, y: y * 1000 });
const lineTo = (to: Point): Step => ({ kind: 'line', to });
const run = (start: Point, ...steps: Step[]): Track => ({ start, steps, closed: false });

/** A head by what it takes of its line. */
const headOf = (cut: number, reach: number, hidden = 0): LineHead => ({
  figure: { kind: 'ellipse', along: 1, across: 1 },
  cut: cut * 1000,
  reach: reach * 1000,
  hidden: hidden * 1000,
});
const [SHORT, LONG] = [headOf(20, 30, 4), headOf(60, 70)];

const LEVEL = run(at(0, 0), lineTo(at(100, 0)));

describe('a line under its heads', () => {
  it('stops short of each, and is out of sight a little further', () => {
    const { left, heads, hidden } = fitHeads(LEVEL, { head: SHORT, tail: headOf(10, 10, 2) });
    expect(left && trackData(left)).toBe('M20000 0L90000 0');
    expect(heads.map(({ at: point, back }) => [point, back])).toEqual([
      [at(0, 0), { x: 1, y: 0 }],
      [at(100, 0), { x: -1, y: 0 }],
    ]);
    expect(hidden).toEqual([4000, 2000]);
    expect(fitHeads(LEVEL, NO_ENDS)).toEqual({ left: LEVEL, heads: [], hidden: [0, 0] });
  });

  it('points away from where it is out of reach, and shows where it turns there', () => {
    const bent = run(at(0, 0), lineTo(at(18, 0)), lineTo(at(18, 80)));
    const { left, heads, hidden } = fitHeads(bent, { head: SHORT, tail: null });
    // Thirty from its start the line is 18 across and 24 down.
    expect(heads[0]?.back.x).toBeCloseTo(0.6, 9);
    expect(heads[0]?.back.y).toBeCloseTo(0.8, 9);
    expect(left?.start.x).toBeCloseTo(12_000, 6);
    expect(left?.start.y).toBeCloseTo(16_000, 6);
    expect(left?.steps).toEqual([lineTo(at(18, 80))]);
    expect(hidden).toEqual([0, 0]);
  });

  const curve: Step = { kind: 'quad', c1: at(60, 0), to: at(90, 80) };

  it('goes straight to where its curve comes out from under one that is cut shorter', () => {
    const { left, heads } = fitHeads(run(at(0, 0), curve), { head: SHORT, tail: null });
    const [onto, rest] = left?.steps ?? [];
    expect([onto?.kind, rest?.kind, left?.steps.length]).toEqual(['line', 'quad', 2]);
    expect(apart(at(0, 0), onto?.to ?? at(0, 0))).toBeCloseTo(30_000, 3);
    expect(apart(at(0, 0), left?.start ?? at(0, 0))).toBeCloseTo(20_000, 3);
    const [back, to] = [heads[0]?.back, onto?.to];
    expect((back?.x ?? 0) * 30_000).toBeCloseTo(to?.x ?? NaN, 3);
    expect(rest?.to).toEqual(at(90, 80));
  });

  it('has nothing but its curve left where one is cut as far as it reaches', () => {
    const { left, hidden } = fitHeads(run(at(0, 0), curve), {
      head: headOf(30, 30, 5),
      tail: null,
    });
    expect(left?.steps.map(({ kind }) => kind)).toEqual(['quad']);
    expect(apart(at(0, 0), left?.start ?? at(0, 0))).toBeCloseTo(30_000, 3);
    expect(hidden).toEqual([0, 0]);
  });

  it('is gone where they take all of it, and both of them are there', () => {
    const short = run(at(0, 0), lineTo(at(50, 0)));
    const { left, heads, hidden } = fitHeads(short, { head: LONG, tail: SHORT });
    expect(left).toBeNull();
    // The tail of a line with none left is that of the line as it was.
    expect(heads.map(({ at: point, back }) => [point, back])).toEqual([
      [at(0, 0), { x: 1, y: 0 }],
      [at(50, 0), { x: -1, y: 0 }],
    ]);
    expect(hidden[0]).toBe(0);
    // What the first head leaves the second may take.
    const both = fitHeads(LEVEL, { head: LONG, tail: LONG });
    expect([both.left, both.heads.length]).toEqual([null, 2]);
    expect(fitHeads(short, { head: SHORT, tail: null }).left).not.toBeNull();
  });

  it('points the way its line sets out where it takes nothing of it, and leaves it whole', () => {
    const none = headOf(0, 0);
    const slanted = run(at(0, 0), lineTo(at(30, 40)), lineTo(at(30, 90)));
    const { left, heads, hidden } = fitHeads(slanted, { head: none, tail: none });
    expect(left).toEqual(slanted);
    expect(heads.map(({ at: point, back }) => [point, back])).toEqual([
      [at(0, 0), { x: 0.6, y: 0.8 }],
      [at(30, 90), { x: 0, y: -1 }],
    ]);
    expect(hidden).toEqual([0, 0]);
    // A curve sets out along its tangent.
    const [head] = fitHeads(run(at(0, 0), curve), { head: none, tail: null }).heads;
    expect(head?.back.x).toBeCloseTo(1, 4);
    expect(head?.back.y).toBeCloseTo(0, 2);
    const nowhere = run(at(5, 5), lineTo(at(5, 5)));
    expect(fitHeads(nowhere, { head: none, tail: none }).heads).toEqual([]);
  });

  it('points nowhere where it ends where it starts, and is not drawn', () => {
    const returned = run(at(0, 0), lineTo(at(10, 0)), lineTo(at(0, 0)));
    expect(fitHeads(returned, { head: SHORT, tail: null })).toEqual({
      left: null,
      heads: [],
      hidden: [0, 0],
    });
    expect(fitHeads(returned, { head: SHORT, tail: SHORT }).heads).toEqual([]);
  });
});

/* -------------------------------------------------------------------------- */
/* caps and dashes                                                            */
/* -------------------------------------------------------------------------- */

/** Ten wide, black and solid but for what is said. */
const penOf = (line: Partial<Line>, pen: Partial<Pen> = {}): Pen => {
  const plain: Line = {
    ...{ w: 10_000, cap: null, cmpd: null, algn: null, fill: null },
    ...{ dash: null, join: null, headEnd: null, tailEnd: null },
  };
  const resolved = resolveLine({ ...plain, ...line });
  return {
    ...{ line: resolved, width: 10_000, inset: false, grows: { x: 0, y: 0 }, thin: null },
    // A pixel is a thousand units.
    inPixels: ({ x, y }) => ({ x: x / 1000, y: y / 1000 }),
    ...pen,
  };
};
const DASH = { kind: 'preset', val: 'dash' } as const;

const open = (to: number): readonly PathSegment[] => [
  { kind: 'move', to: at(0, 0) },
  lineTo(at(to, 0)),
];
const drawn = (segments: readonly PathSegment[], pen: Pen, ends: Ends = NO_ENDS) => {
  const line = drawnLine(segments, pen, ends);
  if (line === null) throw new Error('drawn as it is written');
  return line;
};

describe('what a pen draws of a path', () => {
  it('is the path as it is written, but for heads, dashes and an inset pen', () => {
    expect(drawnLine(open(100), penOf({}), NO_ENDS)).toBeNull();
    expect(drawnLine(open(100), penOf({ cap: 'sq' }), NO_ENDS)).toBeNull();
    expect(drawnLine(open(100), penOf({ w: 0, dash: DASH }), NO_ENDS)).toBeNull();
    expect(drawnLine(open(100), penOf({ dash: DASH }), NO_ENDS)).not.toBeNull();
    expect(drawnLine(open(100), penOf({}, { inset: true }), NO_ENDS)).not.toBeNull();
    expect(drawnLine(open(100), penOf({}), { head: SHORT, tail: null })).not.toBeNull();
  });

  it('is half a pen more of an end with a square cap and no head', () => {
    const { strokes, byPen } = drawn(open(100), penOf({ cap: 'sq' }), { head: SHORT, tail: null });
    // Under its head a line runs on where it is out of sight.
    expect(strokes).toEqual([{ d: 'M16000 0L105000 0', phase: null }]);
    expect(byPen).toBe(true);
    const round = drawn(open(100), penOf({ cap: 'rnd' }), { head: SHORT, tail: null });
    expect(round.strokes).toEqual([{ d: 'M20000 0L100000 0', phase: null }]);
  });

  it('has a square cap straight on before a curve and after one', () => {
    const curve: Step = { kind: 'quad', c1: at(60, 0), to: at(60, 60) };
    const path: readonly PathSegment[] = [{ kind: 'move', to: at(0, 0) }, curve];
    const after = drawn(path, penOf({ cap: 'sq' }), { head: headOf(1, 1), tail: null });
    const [, x, y] =
      /^M[^A-Z]+Q[^A-Z]+ 60000 60000L(\S+) (\S+)$/.exec(after.strokes[0]?.d ?? '') ?? [];
    // Its last thousandth is as good as straight: half a pen on it is a thousandth of that aside.
    expect(apart({ x: Number(x), y: Number(y) }, at(60, 65))).toBeLessThan(5);
    const before = drawn(path, penOf({ cap: 'sq' }), { head: null, tail: headOf(1, 1) });
    const [, u, v] = /^M(\S+) (\S+)L0 0Q/.exec(before.strokes[0]?.d ?? '') ?? [];
    expect(apart({ x: Number(u), y: Number(v) }, at(-5, 0))).toBeLessThan(5);
  });

  it('counts its dashes in the pen as it is drawn', () => {
    // A dash is four pens and the gap after it three.
    const twice = drawn(open(1000), penOf({ dash: DASH, cap: 'sq' }, { width: 20_000 }));
    expect(twice.strokes[0]).toEqual({ d: 'M-10000 0L80000 0M980000 0L1010000 0', phase: null });
    expect(twice.strokes[1]).toEqual({ d: 'M140000 0L920000 0', phase: 140_000 });
    expect(twice.byPen).toBe(true);
    // Between one dash and none, or two, there is nothing for the browser to dash.
    for (const [to, d] of [
      [100, 'M-10000 0L80000 0'],
      [220, 'M-10000 0L80000 0M140000 0L230000 0'],
    ] as const) {
      const short = drawn(open(to), penOf({ dash: DASH, cap: 'sq' }, { width: 20_000 }));
      expect(short.strokes).toEqual([{ d, phase: null }]);
    }
    const flat = drawn(open(1000), penOf({ dash: DASH }));
    expect(flat.strokes).toEqual([{ d: 'M0 0L1000000 0', phase: 0 }]);
    expect(flat.byPen).toBe(false);
  });

  const box: readonly PathSegment[] = [
    { kind: 'move', to: at(0, 0) },
    lineTo(at(100, 0)),
    lineTo(at(100, 60)),
    lineTo(at(0, 60)),
    { kind: 'close' },
  ];

  it('goes round a dashed outline from the start of its last edge', () => {
    const { strokes, heads } = drawn(box, penOf({ dash: DASH }), { head: SHORT, tail: SHORT });
    expect(strokes).toEqual([{ d: 'M0 60000L0 0L100000 0L100000 60000L0 60000', phase: 0 }]);
    expect(heads).toEqual([]);
    // One that says its start again begins with the edge before that.
    for (const near of [at(0, 0), at(0.0007, -0.0007), at(0.001, 0)]) {
      const again = [...box.slice(0, -1), lineTo(near), { kind: 'close' } as const];
      expect(drawn(again, penOf({ dash: DASH })).strokes[0]?.d).toBe(strokes[0]?.d);
    }
    // A round dash is a pen into its outline.
    expect(drawn(box, penOf({ dash: DASH, cap: 'rnd' })).strokes[0]?.phase).toBe(-10_000);
  });

  it('opens a dashed curve that comes back at its start', () => {
    const lens: readonly PathSegment[] = [
      { kind: 'move', to: at(0, 0) },
      { kind: 'quad', c1: at(50, -40), to: at(100, 0) },
      { kind: 'quad', c1: at(50, 40), to: at(0, 0) },
      { kind: 'close' },
    ];
    expect(drawn(lens, penOf({ dash: DASH })).strokes[0]?.d).toBe(
      'M0 0Q50000 -40000 100000 0Q50000 40000 0 0',
    );
  });

  it('leaves a solid outline closed beside a line with a head', () => {
    const both = [...box, { kind: 'move', to: at(200, 0) } as const, lineTo(at(300, 0))];
    const { strokes, heads } = drawn(both, penOf({}), { head: SHORT, tail: null });
    expect(strokes).toEqual([
      { d: 'M0 0L100000 0L100000 60000L0 60000ZM216000 0L300000 0', phase: null },
    ]);
    expect(heads).toHaveLength(1);
  });

  it('fills an inset pen dash by dash, and strokes nothing', () => {
    const inset = { inset: true, width: 20_000 };
    const solid = drawn(open(1000), penOf({}, inset));
    expect([solid.strokes, solid.band]).toEqual([[], 'M0 10000L1000000 10000L1000000 0L0 0Z']);
    const dashed = drawn(open(300), penOf({ dash: DASH, cap: 'sq' }, inset));
    expect(dashed.band).toBe(
      'M-10000 10000L80000 10000L80000 0L-10000 0Z' +
        'M140000 10000L220000 10000L220000 0L140000 0Z' +
        'M280000 10000L310000 10000L310000 0L280000 0Z',
    );
  });

  /** How many points a path has past its first. */
  const pointsIn = (d: string): number => d.split(/[LC]/).length - 1;

  it('goes along the chords of a curve under an inset pen, of which a small one has few', () => {
    const across = (size: number): readonly PathSegment[] => [
      { kind: 'move', to: at(0, 0) },
      { kind: 'quad', c1: at(size, 0), to: at(size, size) },
    ];
    const pen = penOf({}, { inset: true, width: 2000 });
    // A quad bends a third as far as its corner is off, and one that bends a quarter is a chord.
    expect(pointsIn(drawn(across(0.74), pen).band)).toBe(3);
    expect(pointsIn(drawn(across(0.76), pen).band)).toBeGreaterThan(3);
    const long = Array.from({ length: 64 }, (_, i): Step => ({
      kind: 'quad',
      c1: at(i + 0.5, (i % 2) - 0.5),
      to: at(i + 1, 0),
    }));
    const dashed = penOf({ dash: DASH }, { inset: true, width: 2000 });
    const { band } = drawn([{ kind: 'move', to: at(0, 0) }, ...long], dashed);
    // Eight and six by turns of 72, a curve of two chords at a time.
    const dashes = band.split('M').slice(1);
    expect(dashes).toHaveLength(6);
    for (const dash of dashes) expect(pointsIn(dash)).toBeLessThan(64);
  });

  it('is one solid band where it has more than 50,000 dashes', () => {
    // A dash and a gap are two each.
    const dots = penOf({ dash: { kind: 'preset', val: 'sysDot' } }, { inset: true, width: 2 });
    const bandsOn = (to: number): number => drawn(open(to), dots).band.split('M').length - 1;
    expect(bandsOn(200)).toBe(50_000);
    expect(bandsOn(201)).toBe(1);
  });

  it('draws an outline under an inset pen larger where it is alone in its path', () => {
    const inset = penOf({}, { inset: true, width: 20_000, grows: { x: 2000, y: 3000 } });
    expect(drawn(box, inset).band).toContain('M-2000 63000L102000 63000L102000 -3000L-2000 -3000Z');
    const both = [...box, { kind: 'move', to: at(200, 0) } as const, lineTo(at(300, 0))];
    expect(drawn(both, inset).band).toContain('M0 60000L100000 60000L100000 0L0 0Z');
  });
});
