import { describe, expect, it } from 'vitest';
import pictures from '../../../../corpus/ground-truth/line-ends/pixels.json' with { type: 'json' };
import lines from '../../../../corpus/ground-truth/lines.json' with { type: 'json' };
import snap from '../../../../corpus/ground-truth/snap.json' with { type: 'json' };
import zoom from '../../../../corpus/ground-truth/zoom.json' with { type: 'json' };
import { PaintError } from '../errors.js';
import { COMPOUND_RUNS } from './compound-table.js';
import { PRESET_DASHES, PRESET_DASH_NAMES, isPresetDashName } from './dash-table.js';
import {
  DEFAULT_LINE_CAP,
  DEFAULT_LINE_JOIN,
  DEFAULT_LINE_WIDTH,
  DEFAULT_MITER_LIMIT,
  EMU_PER_POINT,
  compoundRails,
  dashArray,
  dashSegments,
  devicePen,
  resolveLine,
  svgStroke,
  type Line,
} from './line.js';
import {
  BLUR_RADIUS_TO_SIGMA,
  DEFAULT_SHADOW_ALIGN,
  EDGE_GROWTH_PER_RADIUS,
  GLOW_RADIUS_SCALE,
  anchorPoint,
  blurSigma,
  effectFilter,
  filterRegion,
  glowGeometry,
  innerShadowFilter,
  movedBox,
  shadowMatrix,
  shadowOffset,
  softEdgeGeometry,
  type Box,
  type Effect,
  type FilterGraph,
  type FloodColor,
  type OuterShadow,
} from '../effect.js';
import { zoomCases } from '../testing/zoom.js';
import type { Color } from '../types.js';

/* -------------------------------------------------------------------------- */
/* the fixture                                                                */
/* -------------------------------------------------------------------------- */

interface Edge {
  at: number;
  rising: boolean;
}

interface Probe {
  id: string;
  deck: string;
  group: string;
  question: string;
  opened: boolean;
  repaired: boolean | null;
  rect: { x: number; y: number; cx: number; cy: number };
  edges: Edge[];
  total: number;
  cover: string | null;
  columns: { ink: string; span: string; x0: number; scale: number } | null;
  boxes: {
    ink: Box2 | null;
    red: Box2 | null;
    green: Box2 | null;
  } | null;
  export: { pxPerPoint: number; samples: number; start: number; step: number } | null;
  com: { weight: number | null; insetPen: number | null } | null;
}

interface Box2 {
  x0: number;
  y0: number;
  x1: number;
  y1: number;
}

const PROBES = lines.probes as unknown as Probe[];
const FINDINGS = lines.findings as unknown as Record<string, unknown>;
const DASH_W = lines.strokeWidths.dash;
const AH_W = lines.strokeWidths.arrowhead;
const JOIN_W = lines.strokeWidths.join;
const CMPD_W = lines.strokeWidths.cmpd;

function probe(id: string): Probe {
  const found = PROBES.find((p) => p.id === id);
  if (found === undefined) throw new Error(`no probe ${id}`);
  return found;
}

function finding<T>(key: string): T {
  const value = FINDINGS[key];
  if (value === undefined) throw new Error(`no finding ${key}`);
  return value as T;
}

/** Coverage back out of the packed profile. */
function unpack(hex: string): number[] {
  const out: number[] = [];
  for (let i = 0; i + 1 < hex.length; i += 2) out.push(parseInt(hex.slice(i, i + 2), 16) / 255);
  return out;
}

/* -------------------------------------------------------------------------- */
/* the dash arrays                                                            */
/* -------------------------------------------------------------------------- */

describe('the eleven preset dash arrays', () => {
  /**
   * Re-derived from the crossings, exactly as the generator does it.
   *
   * The point is not to test the generator twice. It is that the table shipped
   * in `dash-table.ts` is a *measurement*, and the only thing that keeps it one
   * is a test that goes back to the pixels rather than to the table.
   */
  function derive(name: string): number[] {
    const edges = probe(`dash-${name}`).edges.slice(1, -1);
    const period =
      finding<Record<string, { sequence: number[] }>>('dashArrays')[name]!.sequence.length;
    let start = 0;
    while (start < edges.length && !edges[start]!.rising) start++;
    const pairs: [number, number][] = [];
    for (let k = 0; k < period / 2; k++) {
      const a = edges[start + k * 2]!;
      const b = edges[start + k * 2 + 1]!;
      const c = edges[start + k * 2 + 2]!;
      pairs.push([
        Math.round(((b.at - a.at) / DASH_W) * 1000) / 1000,
        Math.round(((c.at - b.at) / DASH_W) * 1000) / 1000,
      ]);
    }
    let lead = 0;
    for (let i = 1; i < pairs.length; i++) if (pairs[i]![0] > pairs[lead]![0]) lead = i;
    return [...pairs.slice(lead), ...pairs.slice(0, lead)].flat();
  }

  it('has exactly the eleven names PowerPoint spelled for itself', () => {
    expect([...PRESET_DASH_NAMES].sort()).toEqual(
      [
        'dash',
        'dashDot',
        'dot',
        'lgDash',
        'lgDashDot',
        'lgDashDotDot',
        'solid',
        'sysDash',
        'sysDashDot',
        'sysDashDotDot',
        'sysDot',
      ].sort(),
    );
  });

  it('re-derives every shipped array from the measured crossings', () => {
    for (const name of PRESET_DASH_NAMES) {
      if (name === 'solid') {
        expect(PRESET_DASHES[name]).toEqual([]);
        continue;
      }
      const measured = derive(name);
      const shipped = PRESET_DASHES[name]!.flatMap((s) => [s.d, s.sp]);
      expect(shipped.length, name).toBe(measured.length);
      shipped.forEach((value, i) => {
        expect(Math.abs(value - measured[i]!), `${name}[${String(i)}]`).toBeLessThan(0.08);
      });
    }
  });

  it('is whole numbers of stroke widths, every one of them', () => {
    for (const segments of Object.values(PRESET_DASHES)) {
      for (const { d, sp } of segments) {
        expect(Number.isInteger(d)).toBe(true);
        expect(Number.isInteger(sp)).toBe(true);
      }
    }
  });

  it('paints the same as the a:custDash everyone quotes, for all ten', () => {
    const folklore = finding<Record<string, { same: boolean }>>('folklore');
    const disagreed = Object.entries(folklore)
      .filter(([, v]) => !v.same)
      .map(([k]) => k);
    expect(disagreed).toEqual([]);
    expect(Object.keys(folklore)).toHaveLength(10);
  });

  it('scales with @w rather than being an absolute length', () => {
    const scaling = finding<Record<string, number[]>>('widthScaling');
    for (const [w, [, , onPerW, offPerW]] of Object.entries(scaling)) {
      expect(Math.abs(onPerW! - 4), `w=${w} on`).toBeLessThan(0.05);
      expect(Math.abs(offPerW! - 3), `w=${w} off`).toBeLessThan(0.05);
    }
    expect(Object.keys(scaling).sort()).toEqual(['24', '3', '6']);
  });

  it('is none for a line that is solid, however it says so, or has no width to dash by', () => {
    const dashOf = (line: Partial<Line>) => resolveLine({ ...blankLine(), ...line }).dash;
    const dash = { kind: 'preset', val: 'dash' } as const;
    expect(dashOf({ dash: null })).toBeNull();
    expect(dashOf({ dash: { kind: 'preset', val: 'solid' } })).toBeNull();
    expect(dashOf({ dash: { kind: 'custom', stops: [] } })).toBeNull();
    expect(dashOf({ dash, w: 0 })).toBeNull();
    expect(dashOf({ dash })).toEqual(PRESET_DASHES['dash']);
  });

  it('rejects a name outside the eleven with a typed error', () => {
    expect(isPresetDashName('dotDotDash')).toBe(false);
    try {
      dashSegments({ kind: 'preset', val: 'dotDotDash' });
      expect.unreachable();
    } catch (error) {
      expect(error).toBeInstanceOf(PaintError);
      expect((error as PaintError).code).toBe('LINE_DASH_UNKNOWN');
      expect((error as PaintError).token).toBe('dotDotDash');
    }
  });
});

/* -------------------------------------------------------------------------- */
/* the cap, and what it does to a dash                                        */
/* -------------------------------------------------------------------------- */

describe('the cap', () => {
  it('defaults to flat, not to the square ECMA-376 specifies', () => {
    const extents = finding<Record<string, { overshoot: number }>>('capExtents');
    expect(extents['absent']!.overshoot).toBe(0);
    expect(extents['flat']!.overshoot).toBe(0);
    expect(DEFAULT_LINE_CAP).toBe('flat');
    // The measurement that makes it a fact and not a preference: a square cap on
    // the same line overshoots by exactly half a stroke width, and the absent
    // case does not.
    expect(extents['sq']!.overshoot / 24).toBeCloseTo(0.5, 3);
    expect(extents['rnd']!.overshoot / 24).toBeCloseTo(0.5, 3);
  });

  it('leaves the painted dash period alone, whichever cap is asked for', () => {
    const capDash = finding<Record<string, { on: number; off: number; period: number }>>('capDash');
    for (const name of ['dot', 'dash']) {
      const flat = capDash[`${name}-flat`]!;
      for (const cap of ['sq', 'rnd']) {
        const other = capDash[`${name}-${cap}`]!;
        expect(Math.abs(other.on - flat.on), `${name} ${cap} on`).toBeLessThan(0.03);
        expect(Math.abs(other.off - flat.off), `${name} ${cap} off`).toBeLessThan(0.03);
      }
    }
  });

  it('puts a round cap inside its dash, so a dot paints one width and not two', () => {
    const w = 12700;
    // Shorter by a width with the gap as much longer: the round cap adds the width back.
    expect(dashArray(PRESET_DASHES['dash']!, w, 'rnd')).toEqual([3 * w, 4 * w]);
    expect(dashArray(PRESET_DASHES['dash']!, w, 'flat')).toEqual([4 * w, 3 * w]);
  });

  it('draws a round dot along a line a thousandth of its width long, whatever the width', () => {
    // C13 drew its dots so at two points and at nine; a preset's own dot is as short as its caps.
    for (const w of [2 * 12700, 9 * 12700]) {
      const [on, off] = dashArray(PRESET_DASHES['sysDot']!, w, 'rnd');
      expect(on).toBeCloseTo(w / 1000, 6);
      expect(off).toBe(2 * w);
    }
  });

  it('makes every dash and every gap a thousandth of the width at least (C13, `least`)', () => {
    const w = 10_000;
    const none = [{ d: 0, sp: 0 }];
    expect(dashArray([{ d: 0, sp: 0.5 }], w, 'flat')).toEqual([10, 5000]);
    expect(dashArray([{ d: 0.5, sp: 0 }], w, 'sq')).toEqual([5000, 10]);
    expect(dashArray([{ d: 0.0005, sp: 0.002 }], w, 'flat')).toEqual([10, 20]);
    expect(dashArray(none, w, 'flat')).toEqual([10, 10]);
    // A round cap's gap is the least of one before it is given the width its caps take.
    const [on, off] = dashArray(none, w, 'rnd');
    expect(on).toBe(10);
    expect(off).toBeCloseTo(10_010, 6);
  });

  it('leaves the dashes of a square cap flat, and says so to SVG', () => {
    const w = 12700;
    for (const name of ['dot', 'dash', 'sysDot'] as const) {
      expect(dashArray(PRESET_DASHES[name]!, w, 'sq')).toEqual(
        dashArray(PRESET_DASHES[name]!, w, 'flat'),
      );
    }
    const line = { ...blankLine(), w, cap: 'sq' as const };
    expect(svgStroke(resolveLine(line))['stroke-linecap']).toBe('square');
    const dashed = resolveLine({ ...line, dash: { kind: 'preset', val: 'sysDot' } });
    expect(svgStroke(dashed)['stroke-linecap']).toBe('butt');
    // A custom dash with nothing in it is a solid line, its cap with it.
    const empty = svgStroke(resolveLine({ ...line, dash: { kind: 'custom', stops: [] } }));
    expect([empty['stroke-linecap'], empty['stroke-dasharray']]).toEqual(['square', null]);
  });
});

/* -------------------------------------------------------------------------- */
/* widths and alignment                                                       */
/* -------------------------------------------------------------------------- */

describe('width and alignment', () => {
  it('defaults an a:ln with no @w to three quarters of a point', () => {
    expect(DEFAULT_LINE_WIDTH).toBe(9525);
    const widths = finding<Record<string, { comWeight: number | null }>>('widths');
    expect(widths['w-absent']!.comWeight).toBe(0.75);
    expect(widths['w-9525']!.comWeight).toBe(0.75);
    expect(resolveLine(blankLine()).width).toBe(9525);
  });

  it('paints w="0" as a hairline rather than as nothing', () => {
    const widths =
      finding<Record<string, { thickness: number; comWeight: number | null }>>('widths');
    expect(widths['w-zero']!.comWeight).toBe(0);
    // Half a point is one pixel at the export's two pixels to the point.
    expect(widths['w-zero']!.thickness).toBe(0.5);
    expect(probe('w-zero').total).toBeGreaterThan(0);
  });

  it('accepts the 1584pt maximum and covers the slide with it', () => {
    const widths = finding<Record<string, { comWeight: number | null }>>('widths');
    expect(widths['w-max']!.comWeight).toBe(1584);
    // The read column is 300pt tall and every point of it is ink.
    expect(probe('w-max').total).toBeGreaterThan(299);
  });

  it('centres the stroke on the geometry when @algn is absent', () => {
    const alignment = finding<Record<string, { outside: number }>>('alignment');
    expect(alignment['algn-absent']!.outside).toBe(10);
    expect(alignment['algn-ctr']!.outside).toBe(10);
    expect(resolveLine(blankLine()).algn).toBe('ctr');
  });

  it('puts algn="in" right of the way a path runs, which is wholly inside a rectangle', () => {
    const alignment = finding<Record<string, { outside: number }>>('alignment');
    // Half a point is one pixel of antialiasing at the export resolution; the
    // centred cases are out by ten points, which is half the stroke.
    expect(alignment['algn-in']!.outside).toBeLessThanOrEqual(0.5);
    expect(probe('algn-in').com?.insetPen).toBe(-1);
    expect(probe('algn-ctr').com?.insetPen).toBe(0);
  });
});

/* -------------------------------------------------------------------------- */
/* the width at another export width (F2)                                     */
/* -------------------------------------------------------------------------- */

describe('the width at another export width, re-derived from F2', () => {
  const drawnPx = (widthPt: number, scale: number): number =>
    (devicePen(widthPt * EMU_PER_POINT, scale).width / EMU_PER_POINT) * scale;

  it('draws a hairline as one device pixel at every width, 42 of 42', () => {
    const cases = zoomCases('hairline');
    expect(cases).toHaveLength(42);
    for (const c of cases) {
      expect(drawnPx(0, c.scale)).toBe(1);
      expect(Math.abs((c.seen.inkPx ?? 0) - 1)).toBeLessThanOrEqual(zoom.tolerancePx);
    }
    expect(zoom.findings.hairline).toBe('H1');
  });

  it('rounds a stroke to whole pixels and never under one, 56 of 56 and 14 of 14', () => {
    const cases = [...zoomCases('thin'), ...zoomCases('border')];
    expect(cases).toHaveLength(70);
    for (const c of cases) {
      const predicted = drawnPx(c.widthPt, c.scale);
      expect(Number.isInteger(predicted)).toBe(true);
      expect(Math.abs((c.seen.inkPx ?? 0) - predicted)).toBeLessThanOrEqual(zoom.tolerancePx);
    }
    expect(zoom.findings.thin).toBe('T4');
    expect(zoom.findings.border).toBe('T4');
  });

  it('refutes the readings anyone would write first, with their scores', () => {
    const losers = [...zoom.candidates.hairline, ...zoom.candidates.thin].filter(
      (score) => score.model !== 'H1' && score.model !== 'T4',
    );
    expect(losers).toHaveLength(8);
    for (const score of losers) expect(score.fits).toBeLessThan(score.of);
    // Half a point says two pixels at 4 px/pt; the fixture drew one.
    expect(0.5 * 4).toBe(2);
    expect(drawnPx(0, 4)).toBe(1);
    // The true width says a quarter of a pixel for 0.25 pt at 1 px/pt; the fixture drew one.
    expect(0.25 * 1).toBe(0.25);
    expect(drawnPx(0.25, 1)).toBe(1);
    // Rounding up says two pixels for 1.1 pt at 1.25 px/pt (1.375); the fixture drew one.
    expect(Math.ceil(1.1 * 1.25)).toBe(2);
    expect(drawnPx(1.1, 1.25)).toBe(1);
  });

  it('keeps the dash period at multiples of the drawn width, 7 of 7 on a quarter-point dash', () => {
    const cases = zoomCases('dash').filter((c) => c.id === 'dash-quarter');
    expect(cases).toHaveLength(7);
    const dashed = resolveLine({ ...blankLine(), w: 3175, dash: { kind: 'preset', val: 'dash' } });
    for (const c of cases) {
      const drawn = devicePen(dashed.width, c.scale).width;
      const array = svgStroke(dashed, drawn)['stroke-dasharray'] ?? [];
      const periodPx = (array.reduce((a, b) => a + b, 0) / EMU_PER_POINT) * c.scale;
      expect(Math.abs(periodPx - (c.seen.periodPx ?? 0))).toBeLessThanOrEqual(zoom.tolerancePx);
    }
    expect(zoom.findings.dashOnHairline).toBe('D1');
  });

  it('draws a dashed hairline solid at every width, 21 of 21', () => {
    const cases = zoomCases('dash').filter((c) => c.widthPt === 0);
    expect(cases).toHaveLength(21);
    for (const c of cases) {
      expect(c.seen.periodPx).toBeNull();
      // The 120-px export is resampled; from 240 up the line covers every column.
      if (c.scale >= 0.25) expect(c.seen.coverage).toBe(1);
    }
    expect(zoom.findings.dashOnHairline).toBe('D1');
  });

  it('refuses a device scale under the floor strokes are rounded for', () => {
    expect(() => devicePen(12700, 0)).toThrow(PaintError);
    expect(() => devicePen(12700, Number.NaN)).toThrow(PaintError);
    expect(() => devicePen(12700, 0.04)).toThrow(PaintError);
    // At the floor a hairline is twenty points, the widest one device pixel ever is.
    expect(devicePen(0, 0.05).width).toBe(20 * 12700);
  });
});

/* -------------------------------------------------------------------------- */
/* the pen of a shape turned by other than quarters (C13)                     */
/* -------------------------------------------------------------------------- */

describe('the pen of a shape turned by other than quarters', () => {
  const aslant = (widthPt: number, scale: number): { px: number; shift: number } => {
    const { width, shift } = devicePen(widthPt * EMU_PER_POINT, scale, true);
    return { px: (width / EMU_PER_POINT) * scale, shift };
  };

  it('is as wide as it is written and a pixel at least, and is not moved', () => {
    expect(aslant(2.4, 1).px).toBeCloseTo(2.4, 12);
    expect(aslant(2.4, 2).px).toBeCloseTo(4.8, 12);
    expect(aslant(0.5, 1).px).toBe(1);
    expect(aslant(0, 4).px).toBe(1);
    for (const widthPt of [0, 0.5, 1, 2.4, 3]) expect(aslant(widthPt, 1).shift).toBe(0);
    // Unturned the same pens are whole pixels, the odd ones half a pixel on.
    expect(devicePen(2.4 * EMU_PER_POINT, 1)).toEqual({ width: 2 * EMU_PER_POINT, shift: 0 });
    expect(devicePen(3 * EMU_PER_POINT, 1).shift).toBe(EMU_PER_POINT / 2);
    expect(() => devicePen(12700, 0.04, true)).toThrow(PaintError);
  });

  it('is what every one of the turned lines was drawn with, and whole pixels are not', () => {
    const turned = pictures.findings.find(({ question }) => question === 'turned');
    expect(turned?.winner).toBe('asWritten');
    expect(turned?.fits).toBe('28/28');
    expect(turned?.rivals).toMatchObject({ wholePen: '20/28' });
  });
});

interface SnapMeasure {
  readonly from: number;
  readonly cover: readonly number[];
}

/** Every scored case of one F3 family: the probe's centre and width in device pixels, and what the export inked. */
function snapCases(family: string): {
  id: string;
  scale: number;
  centrePx: number;
  widthPx: number;
  seen: SnapMeasure;
}[] {
  const out: { id: string; scale: number; centrePx: number; widthPx: number; seen: SnapMeasure }[] =
    [];
  const measured = snap.measured as Record<string, Record<string, SnapMeasure>>;
  for (const probe of snap.probes) {
    if (probe.family !== family) continue;
    for (const width of snap.gridWidths) {
      const seen = measured[probe.id]?.[String(width)];
      if (seen === undefined) continue;
      const scale = width / snap.slide.w;
      out.push({
        id: probe.id,
        scale,
        centrePx: probe.centrePt * scale,
        widthPx: (probe.widthPt ?? 0) * scale,
        seen,
      });
    }
  }
  return out;
}

describe('the pen on the device grid, re-derived from F3', () => {
  const penOf = (widthPx: number, scale: number): { px: number; shiftPx: number } => {
    const pen = devicePen((widthPx / scale) * EMU_PER_POINT, scale);
    return {
      px: (pen.width / EMU_PER_POINT) * scale,
      shiftPx: (pen.shift / EMU_PER_POINT) * scale,
    };
  };
  /** The rows the export inked to at least half, as `[first, last]`. */
  const inkedRows = (seen: SnapMeasure): [number, number] => {
    const rows = seen.cover.map((v, i) => [seen.from + i, v] as const).filter(([, v]) => v >= 0.5);
    return [rows[0]![0], rows[rows.length - 1]![0]];
  };

  it('puts an odd pen on pixel centres and an even one on the grid, 328 of 336 strokes and the 8 it departs from', () => {
    const cases = snapCases('stroke');
    expect(cases).toHaveLength(336);
    let departed = 0;
    for (const c of cases) {
      const { px, shiftPx } = penOf(c.widthPx, c.scale);
      expect(Number.isInteger(px), c.id).toBe(true);
      expect(shiftPx, c.id).toBe(px % 2 === 1 ? 0.5 : 0);
      // The band the rule predicts, and the rows the export inked: the same rows.
      const centre = Math.floor(c.centrePx + 0.5) + shiftPx;
      const top = Math.round(centre - px / 2);
      if (c.widthPx - Math.floor(c.widthPx) === 0.5 && c.scale === 1.25) {
        departed += 1;
        continue;
      }
      expect(inkedRows(c.seen), `${c.id}@${String(c.scale)}`).toEqual([top, top + px - 1]);
    }
    // The 2-pt probes at 1200: an exact half the export rounded down, held by the next test.
    expect(departed).toBe(8);
    expect(snap.findings.stroke).toBe('SP');
  });

  it('rounds an exact half pixel up, as every power-of-two export does and the 1200 export does not', () => {
    // 1.5 to 6.5 points at one pixel to the point: two to seven pixels, crisp.
    expect(penOf(1.5, 1).px).toBe(2);
    expect(penOf(2.5, 1).px).toBe(3);
    expect(penOf(4.5, 1).px).toBe(5);
    expect(penOf(6.5, 1).px).toBe(7);
    // The same halves at a quarter and at two pixels to the point: 6, 10 and 14 points at 240,
    // 0.75 to 2.75 at 1920, every one drawn the pen wide the rule says.
    const halves = snapCases('tie').filter(
      (k) => k.widthPx > 1 && k.widthPx - Math.floor(k.widthPx) === 0.5 && k.scale !== 1.25,
    );
    expect([...new Set(halves.map((k) => k.scale))].sort((a, b) => a - b)).toEqual([0.25, 1, 2]);
    expect(halves).toHaveLength(28);
    for (const c of halves) {
      const [first, last] = inkedRows(c.seen);
      expect(last - first + 1, `${c.id}@${String(c.scale)}`).toBe(penOf(c.widthPx, c.scale).px);
      expect(penOf(c.widthPx, c.scale).px).toBe(Math.ceil(c.widthPx));
    }
    // The 3-pt strokes at 480 are a pixel and a half, and drew two.
    const atHalfScale = snapCases('stroke').filter((k) => k.scale === 0.5 && k.widthPx === 1.5);
    expect(atHalfScale).toHaveLength(8);
    for (const c of atHalfScale) {
      const [first, last] = inkedRows(c.seen);
      expect(last - first + 1, c.id).toBe(2);
    }
    // At 1200 the same half went down and drew astride the pixel centre; the page never draws
    // at a scale that is not a power of two (ADR 0054).
    const straddled = snapCases('tie').filter(
      (k) => k.scale === 1.25 && k.widthPx - Math.floor(k.widthPx) === 0.5,
    );
    expect(straddled).toHaveLength(16);
    for (const c of straddled) {
      expect(
        c.seen.cover.filter((v) => v > 0.4 && v < 0.6),
        c.id,
      ).toHaveLength(2);
      expect(penOf(c.widthPx, c.scale).px).toBe(Math.ceil(c.widthPx));
    }
  });

  it('shifts a hairline and a one-pixel pen alike, and refuses a scale under the floor', () => {
    expect(penOf(0, 1)).toEqual({ px: 1, shiftPx: 0.5 });
    expect(penOf(0.25, 1)).toEqual({ px: 1, shiftPx: 0.5 });
    expect(penOf(2, 2)).toEqual({ px: 2, shiftPx: 0 });
    expect(penOf(3, 2)).toEqual({ px: 3, shiftPx: 0.5 });
    expect(devicePen(12700, 1)).toEqual({ width: 12700, shift: 6350 });
    expect(devicePen(12700, 4)).toEqual({ width: 12700, shift: 0 });
    expect(devicePen(12700, 0.25).shift).toBe(2 * 12700);
    expect(() => devicePen(12700, 0.04)).toThrow(PaintError);
  });
});

describe('the compound strokes', () => {
  it('re-derives every shipped division from the measured crossings', () => {
    const compound = finding<Record<string, { at: number[] }>>('compound');
    for (const [name, runs] of Object.entries(COMPOUND_RUNS)) {
      const at = compound[`cmpd-${name}`]!.at;
      expect(runs.length, name).toBe(at.length - 1);
      runs.forEach((run, i) => {
        expect(Math.abs(run - (at[i + 1]! - at[i]!)), `${name}[${String(i)}]`).toBeLessThan(0.01);
      });
    }
  });

  it('subdivides @w rather than adding to it - every form sums to one', () => {
    for (const [name, runs] of Object.entries(COMPOUND_RUNS)) {
      const total = runs.reduce((a, b) => a + b, 0);
      expect(Math.abs(total - 1), name).toBeLessThan(0.001);
    }
  });

  it('puts the thick rail outside for thickThin and inside for thinThick', () => {
    expect(COMPOUND_RUNS['thickThin']![0]).toBeCloseTo(0.6, 3);
    expect(COMPOUND_RUNS['thinThick']![0]).toBeCloseTo(0.2, 3);
    expect(COMPOUND_RUNS['thickThin']!.at(-1)).toBeCloseTo(0.2, 3);
    expect(COMPOUND_RUNS['thinThick']!.at(-1)).toBeCloseTo(0.6, 3);
  });

  it('lays a centred double stroke across the geometry, not beside it', () => {
    const w = 36000;
    const rails = compoundRails('dbl', w, 'ctr');
    expect(rails).toHaveLength(2);
    expect(rails[0]!.width).toBeCloseTo(w / 3, 6);
    expect(rails[1]!.width).toBeCloseTo(w / 3, 6);
    // Outer rail centred a third of the width outward, inner a third inward.
    expect(rails[0]!.offset).toBeCloseTo(-w / 3, 6);
    expect(rails[1]!.offset).toBeCloseTo(w / 3, 6);
    const span = rails[1]!.offset + rails[1]!.width / 2 - (rails[0]!.offset - rails[0]!.width / 2);
    expect(span).toBeCloseTo(w, 6);
  });

  it('lays an inset double stroke from the edge inwards', () => {
    const w = 36000;
    const rails = compoundRails('dbl', w, 'in');
    expect(rails[0]!.offset).toBeCloseTo(w / 6, 6);
    expect(rails[1]!.offset).toBeCloseTo((5 * w) / 6, 6);
    // Which is exactly what the measurement saw: crossings at 0, 1/3, 2/3 and 1
    // of the width, all inside the shape.
    const compound = finding<Record<string, { at: number[] }>>('compound');
    const at = compound['cmpd-dbl-in']!.at;
    expect(at[0]).toBeCloseTo(0, 1);
    expect(at.at(-1)).toBeCloseTo(1, 1);
  });

  it('gives tri five runs, thickest in the middle', () => {
    const runs = COMPOUND_RUNS['tri']!;
    expect(runs).toHaveLength(5);
    expect(runs[2]).toBeCloseTo(1 / 3, 3);
    expect(compoundRails('tri', 36000, 'ctr')).toHaveLength(3);
  });

  it('rejects a compound name outside the five', () => {
    try {
      compoundRails('quad', 12700, 'ctr');
      expect.unreachable();
    } catch (error) {
      expect(error).toBeInstanceOf(PaintError);
      expect((error as PaintError).code).toBe('LINE_COMPOUND_UNKNOWN');
    }
  });
});

/* -------------------------------------------------------------------------- */
/* joins                                                                      */
/* -------------------------------------------------------------------------- */

describe('joins', () => {
  it('defaults to round, which is not what SVG defaults to', () => {
    const joins = finding<Record<string, { inWidths: number }>>('joins');
    expect(joins['join-absent']!.inWidths).toBe(joins['join-round']!.inWidths);
    expect(joins['join-absent']!.inWidths).toBeCloseTo(0.5, 2);
    expect(joins['join-bevel']!.inWidths).toBeLessThan(0.4);
    expect(DEFAULT_LINE_JOIN).toBe('round');
    expect(resolveLine(blankLine()).join.kind).toBe('round');
  });

  it('has a default miter limit of eight, bracketed to a tenth', () => {
    const limits = finding<Record<string, { ratio: number; clipped: boolean }>>('miterLimits');
    const full = Object.values(limits)
      .filter((v) => !v.clipped)
      .map((v) => v.ratio);
    const clipped = Object.values(limits)
      .filter((v) => v.clipped)
      .map((v) => v.ratio);
    expect(Math.max(...full)).toBeLessThan(8);
    expect(Math.min(...clipped)).toBeGreaterThanOrEqual(8);
    // The bracket is tight: 7.91 is full and 8.0 is not.
    expect(Math.max(...full)).toBeGreaterThan(7.9);
    expect(DEFAULT_MITER_LIMIT).toBe(8);
    expect(resolveLine(blankLine()).join.limit).toBe(8);
  });

  it('measures @lim against the whole stroke width, not half of it', () => {
    const units = finding<Record<string, { limitPct: number; clipped: boolean }>>('miterUnits');
    // The corner's own miter ratio is 5.
    expect(units['mlim-400']!.clipped).toBe(true);
    expect(units['mlim-600']!.clipped).toBe(false);
    // In half-width units the change would have fallen between 800% and 1200%.
    expect(units['mlim-200']!.clipped).toBe(true);
    expect(units['mlim-1000']!.clipped).toBe(false);
  });

  it('writes both the join and the limit into SVG rather than relying on defaults', () => {
    const stroke = svgStroke(resolveLine(blankLine()));
    expect(stroke['stroke-linejoin']).toBe('round');
    expect(stroke['stroke-miterlimit']).toBe(8);
    expect(stroke['stroke-linecap']).toBe('butt');
  });
});

/* -------------------------------------------------------------------------- */
/* the blur, and the three things that use it                                 */
/* -------------------------------------------------------------------------- */

describe('the blur', () => {
  interface Rule {
    element: string;
    declared: number;
    r: number;
    sigmaOverR: number;
    offsetOverR: number;
  }
  const RULES = finding<{ rules: Rule[] }>('blurRule').rules;

  it('is one third of the radius, on all four elements', () => {
    expect(RULES.length).toBeGreaterThanOrEqual(14);
    for (const rule of RULES) {
      expect(
        Math.abs(rule.sigmaOverR - BLUR_RADIUS_TO_SIGMA),
        `${rule.element} ${String(rule.declared)}`,
      ).toBeLessThan(0.005);
    }
    expect(BLUR_RADIUS_TO_SIGMA).toBeCloseTo(1 / 3, 10);
    expect(blurSigma(30000)).toBe(10000);
  });

  it('covers all four elements and not just one', () => {
    expect(new Set(RULES.map((r) => r.element))).toEqual(
      new Set(['outerShdw', 'blur', 'glow', 'softEdge']),
    );
  });

  it('is a Gaussian, not merely something that spreads', () => {
    const fits = finding<Record<string, { worst: number; blurRad: number }>>('blurFits');
    for (const [id, fit] of Object.entries(fits)) {
      if (fit.blurRad === 0) continue;
      // An error function fitted to the measured edge, in units of full scale.
      expect(fit.worst * 255, id).toBeLessThan(1.5);
    }
  });

  it('is isotropic, to the byte', () => {
    const isotropy = finding<Record<string, { samples: number; worst: number }>>('blurIsotropy');
    for (const [rad, record] of Object.entries(isotropy)) {
      expect(record.samples, rad).toBeGreaterThan(20);
      expect(record.worst, rad).toBe(0);
    }
  });

  it('leaves the edge where it was for a shadow and a plain blur', () => {
    for (const rule of RULES.filter((r) => r.element === 'outerShdw' || r.element === 'blur')) {
      expect(Math.abs(rule.offsetOverR), rule.element).toBeLessThan(0.05);
    }
  });

  it('moves the edge nine tenths of a radius for a glow and a soft edge', () => {
    // The tolerance is the measurement's own resolution and not a round number.
    // The edge position is recovered from a 1920-wide export, so it is good to
    // about a quarter of a point; as a fraction of r that is 0.25/r, which is a
    // tenth at r=2 and a hundredth at r=32. A flat tolerance would either pass
    // the small radii on nothing or fail them on noise.
    for (const rule of RULES.filter((r) => r.element === 'glow' || r.element === 'softEdge')) {
      const resolution = 0.25 / rule.r;
      expect(
        Math.abs(Math.abs(rule.offsetOverR) - EDGE_GROWTH_PER_RADIUS),
        `${rule.element} ${String(rule.declared)}pt, r=${String(rule.r)}`,
      ).toBeLessThan(0.02 + resolution);
    }
    // And the largest radius, where the resolution is finest, pins it hardest.
    const finest = RULES.filter((r) => r.element === 'softEdge').sort((a, b) => b.r - a.r)[0]!;
    expect(finest.r).toBe(32);
    expect(Math.abs(Math.abs(finest.offsetOverR) - EDGE_GROWTH_PER_RADIUS)).toBeLessThan(0.01);
    // Outward for a glow, inward for a soft edge.
    expect(RULES.filter((r) => r.element === 'glow').every((r) => r.offsetOverR > 0)).toBe(true);
    expect(RULES.filter((r) => r.element === 'softEdge').every((r) => r.offsetOverR < 0)).toBe(
      true,
    );
  });

  it('halves a glow radius before applying either constant', () => {
    expect(GLOW_RADIUS_SCALE).toBe(0.5);
    for (const rule of RULES.filter((r) => r.element === 'glow')) {
      expect(rule.r).toBe(rule.declared / 2);
    }
    const glow = glowGeometry(16000);
    expect(glow.sigma).toBeCloseTo(8000 / 3, 6);
    expect(glow.grow).toBeCloseTo(8000 * 0.9, 6);
    const soft = softEdgeGeometry(16000);
    expect(soft.sigma).toBeCloseTo(16000 / 3, 6);
    expect(soft.shrink).toBeCloseTo(16000 * 0.9, 6);
  });

  it('refuses a negative radius with a typed error', () => {
    try {
      blurSigma(-1);
      expect.unreachable();
    } catch (error) {
      expect(error).toBeInstanceOf(PaintError);
      expect((error as PaintError).code).toBe('EFFECT_NEGATIVE_RADIUS');
    }
  });
});

/* -------------------------------------------------------------------------- */
/* the shadow as a transform                                                  */
/* -------------------------------------------------------------------------- */

describe('the shadow', () => {
  const BOX: Box = { x: 0, y: 0, w: 100, h: 100 };
  const shadowBox = (shadow: OuterShadow, box: Box): Box =>
    movedBox(shadowMatrix(shadow, box), box);

  it('points dir=0 along +x and turns it toward +y', () => {
    const dirs = finding<Record<string, { dx: number | null; dy: number | null }>>('shadowDirs');
    for (const [deg, measured] of Object.entries(dirs)) {
      const { dx, dy } = shadowOffset(30, Number(deg) * 60000);
      expect(Math.abs(dx - measured.dx!), `dir=${deg} dx`).toBeLessThan(0.6);
      expect(Math.abs(dy - measured.dy!), `dir=${deg} dy`).toBeLessThan(0.6);
    }
    expect(Object.keys(dirs)).toHaveLength(8);
  });

  it('anchors an untransformed shadow nowhere in particular', () => {
    const shadow = plainShadow({ dist: 200, dir: 0 });
    expect(shadowBox(shadow, BOX)).toEqual({ x: 200, y: 0, w: 100, h: 100 });
  });

  it('defaults @algn to bottom centre, which is what the schema says too', () => {
    expect(DEFAULT_SHADOW_ALIGN).toBe('b');
    expect(anchorPoint('b', BOX)).toEqual({ x: 50, y: 100 });
    // sx doubles about the horizontal centre; sy doubles upward from the bottom.
    const doubled = shadowBox(plainShadow({ sx: 200000, sy: 200000 }), BOX);
    expect(doubled).toEqual({ x: -50, y: -100, w: 200, h: 200 });
  });

  it('reproduces every affine the experiment measured', () => {
    const affine =
      finding<Record<string, { dx0: number; dy0: number; dw: number; dh: number }>>('shadowAffine');
    // The probes were a 100 x 55pt block with the shadow thrown 200pt right.
    const shapeBox: Box = { x: 0, y: 0, w: 100, h: 55 };
    const cases: Record<string, Partial<Parameters<typeof plainShadow>[0]>> = {
      'shdw-plain': {},
      'shdw-sx': { sx: 200000 },
      'shdw-sy': { sy: 200000 },
      'shdw-syneg': { sy: -100000 },
      'shdw-kx': { kx: 20 * 60000 },
      'shdw-ky': { ky: 20 * 60000 },
      'shdw-algn-bl': { sx: 200000, sy: 200000, algn: 'bl' },
      'shdw-algn-ctr': { sx: 200000, sy: 200000, algn: 'ctr' },
      'shdw-algn-tl': { sx: 200000, sy: 200000, algn: 'tl' },
      'shdw-algn-absent': { sx: 200000, sy: 200000 },
    };
    const control = shadowBox(plainShadow({ dist: 200, dir: 0 }), shapeBox);
    for (const [id, options] of Object.entries(cases)) {
      const measured = affine[id];
      if (measured === undefined) continue;
      const box = shadowBox(plainShadow({ dist: 200, dir: 0, ...options }), shapeBox);
      expect(Math.abs(box.x - control.x - measured.dx0), `${id} dx0`).toBeLessThan(1);
      expect(Math.abs(box.y - control.y - measured.dy0), `${id} dy0`).toBeLessThan(1);
      expect(Math.abs(box.w - control.w - measured.dw), `${id} dw`).toBeLessThan(1);
      expect(Math.abs(box.h - control.h - measured.dh), `${id} dh`).toBeLessThan(1);
    }
  });

  it('builds a matrix that is the identity when nothing is asked of it', () => {
    // The one case where the answer is knowable without measuring anything, and
    // therefore the one that catches an anchor term left in by mistake: with no
    // scale, no skew and no offset, every anchor must give the identity.
    for (const algn of ['tl', 't', 'tr', 'l', 'ctr', 'r', 'bl', 'b', 'br'] as const) {
      const matrix = shadowMatrix(plainShadow({ algn }), BOX);
      expect(matrix.map((v) => Math.round(v * 1e9) / 1e9)).toEqual([1, 0, 0, 1, 0, 0]);
    }
  });

  it('widens a skewed shadow by the height times the tangent', () => {
    // kx=20 degrees on a 100 x 55pt block widened the measured box by 20pt, and
    // 55 * tan(20 degrees) is 20.02.
    const box: Box = { x: 0, y: 0, w: 100, h: 55 };
    const skewed = shadowBox(plainShadow({ kx: 20 * 60000 }), box);
    expect(skewed.w - box.w).toBeCloseTo(box.h * Math.tan((20 * Math.PI) / 180), 6);
    expect(skewed.h).toBeCloseTo(box.h, 6);
  });

  it('mirrors about the anchor for sy=-100%', () => {
    const box = shadowBox(plainShadow({ sy: -100000 }), { x: 0, y: 0, w: 100, h: 55 });
    // Bottom-anchored, so the mirror leaves the bottom edge and moves the box
    // down by its own height.
    expect(box.y).toBeCloseTo(55, 6);
    expect(box.h).toBeCloseTo(55, 6);
  });

  it('is in the rectangle round where its matrix moves the corners of its box', () => {
    const box: Box = { x: 30, y: 20, w: 100, h: 55 };
    const matrices = [
      [1, 0.5, 0.25, 1, 7, 9],
      [1, 0.5, -0.25, 1, 7, 9],
      [-2, 0.5, -0.75, -1, 7, 9],
      [0, 3, -2, 0, -7, 11],
    ] as const;
    for (const matrix of matrices) {
      const [a, b, c, d, e, f] = matrix;
      const corners = [0, 1, 2, 3].map((i) => {
        const [x, y] = [box.x + (i % 2) * box.w, box.y + (i >> 1) * box.h];
        return { x: a * x + c * y + e, y: b * x + d * y + f };
      });
      const [across, down] = [corners.map(({ x }) => x), corners.map(({ y }) => y)];
      const { x, y, w, h } = movedBox(matrix, box);
      expect([x, y]).toEqual([Math.min(...across), Math.min(...down)]);
      expect([x + w, y + h]).toEqual([Math.max(...across), Math.max(...down)]);
    }
  });

  it('turns with the shape only when rotWithShape says so', () => {
    const rot = finding<Record<string, { centre: [number, number] | null }>>('rotWithShape');
    const still = rot['shdw-rotwith0']!.centre!;
    const turned = rot['shdw-rotwith1']!.centre!;
    // The shape is at 45 degrees and the shadow is thrown 80pt at dir=0.
    // Without rotWithShape it stays horizontal; with it, it follows the shape.
    const shape0: [number, number] = [120 + 60, 160 + 30];
    const shape1: [number, number] = [520 + 60, 160 + 30];
    expect(Math.abs(still[0] - shape0[0] - 80)).toBeLessThan(2);
    expect(Math.abs(still[1] - shape0[1])).toBeLessThan(2);
    expect(Math.abs(turned[0] - shape1[0] - 80 * Math.cos(Math.PI / 4))).toBeLessThan(2);
    expect(Math.abs(turned[1] - shape1[1] - 80 * Math.sin(Math.PI / 4))).toBeLessThan(2);
  });

  it('darkens the inside edge that dir points at, not the opposite one', () => {
    const inner = finding<Record<string, { peakAt: number; extent: number }>>('innerShadow');
    // The shape is 200pt wide. dir=0 darkens the right inside edge at 180pt in;
    // dir=180 darkens the left one at 0.
    expect(inner['inner-dist']!.peakAt).toBeGreaterThan(170);
    expect(inner['inner-dist180']!.peakAt).toBeLessThan(2);
  });
});

/* -------------------------------------------------------------------------- */
/* the filter graph                                                           */
/* -------------------------------------------------------------------------- */

describe('the filter graph', () => {
  const BOX: Box = { x: 0, y: 0, w: 100000, h: 100000 };
  const BLACK: Color = { space: 'rgb', hex: '000000', transforms: [] } as unknown as Color;
  const colorOf = (): FloodColor => ({ css: '#000000', alpha: 1 });
  const GLOW: Effect = { kind: 'glow', rad: 30000, color: BLACK };
  const SOFT: Effect = { kind: 'softEdge', rad: 30000 };
  const SHADOW = plainShadow({ dist: 40000, dir: 0 });
  const BLUR: Effect = { kind: 'blur', rad: 30000, grow: true };
  const KEPT: Effect = { kind: 'blur', rad: 30000, grow: false };
  const innerShadow = (over: Partial<OuterShadow>): Effect => ({
    ...plainShadow(over),
    kind: 'innerShdw',
  });

  /** How far past what it is of a graph's room goes, on each side. */
  function roomOf(graph: FilterGraph, ink: Box = BOX): Readonly<Record<string, number>> {
    const { x, y, w, h } = filterRegion(graph, ink);
    const [right, bottom] = [x + w - ink.x - ink.w, y + h - ink.y - ink.h];
    const sides = { left: ink.x - x, top: ink.y - y, right, bottom };
    return Object.fromEntries(Object.entries(sides).map(([side, by]) => [side, Math.round(by)]));
  }
  const graphOf = (effects: readonly Effect[], ink = BOX): FilterGraph =>
    effectFilter(effects, BOX, ink, colorOf);
  const all = (by: number) => ({ left: by, top: by, right: by, bottom: by });

  it('has room for a shadow wherever it lands, blurred, scaled or neither', () => {
    // Thrown 50000 right, blurred with sigma 10000, three sigmas of reach.
    const soft = plainShadow({ dist: 50000, dir: 0, blurRad: 30000 });
    expect(roomOf(graphOf([soft]))).toEqual({ left: 0, top: 30000, right: 80000, bottom: 30000 });
    const hard = plainShadow({ dist: 50000, dir: 10800000 });
    expect(roomOf(graphOf([hard]))).toEqual({ left: 50000, top: 0, right: 0, bottom: 0 });
    const doubled = plainShadow({ sx: 200000, sy: 200000 });
    const room = { left: 50000, top: 100000, right: 50000, bottom: 0 };
    expect(roomOf(graphOf([doubled]))).toEqual(room);
  });

  it('has room for what an inner shadow is left bare by', () => {
    const inner = innerShadow({ dist: 20000, dir: 0, blurRad: 30000 });
    const room = { left: 50000, top: 30000, right: 10000, bottom: 30000 };
    expect(roomOf(innerShadowFilter([inner], colorOf))).toEqual(room);
  });

  it('has room for a shadow of all that is painted before it, and of no more', () => {
    // A glow reaches 28500 out, and its shadow is thrown up with it.
    const up = plainShadow({ dist: 40000, dir: 16200000 });
    expect(roomOf(graphOf([GLOW, up]))).toEqual({ ...all(28500), top: 68500 });
    // A blur reaches 30000 out until it is cut, and its shadow is of what that leaves.
    const right = plainShadow({ dist: 100000, dir: 0 });
    expect(roomOf(graphOf([KEPT, right]))).toEqual({ ...all(30000), right: 100000 });
  });

  it('takes what is left of a picture to paint as far as all of it does', () => {
    const left: FilterGraph = [
      { op: 'offset', in: 'SourceGraphic', result: 'e0', dx: 60000, dy: 0 },
      { op: 'composite', in: 'SourceGraphic', in2: 'e0', operator: 'out', result: 'e1' },
      { op: 'offset', in: 'e1', result: 'e2', dx: -30000, dy: 0 },
    ];
    expect(roomOf(left)).toEqual({ left: 30000, top: 0, right: 60000, bottom: 0 });
  });

  it('has room for a glow and a blur on every side, and for a soft edge what its blur gives back', () => {
    expect(roomOf(graphOf([GLOW]))).toEqual(all(28500));
    expect(roomOf(graphOf([BLUR]))).toEqual(all(30000));
    expect(roomOf(graphOf([SOFT]))).toEqual(all(3000));
  });

  it('cuts a blur that does not grow to all that is painted, and no other', () => {
    const ink: Box = { x: -5000, y: -8000, w: 120000, h: 130000 };
    const windowsOf = (...effects: readonly Effect[]) =>
      graphOf(effects, ink).flatMap((step) => (step.op === 'flood' ? [step.within] : []));
    expect(windowsOf(KEPT)).toEqual([ink]);
    const window = { op: 'flood', color: '#000000', opacity: 1, within: ink };
    expect(graphOf([KEPT], ink)).toContainEqual(expect.objectContaining(window));
    expect(windowsOf(BLUR)).toEqual([]);
    // A glow of it is flooded with its color, and is not cut itself.
    expect(windowsOf(KEPT, GLOW)).toEqual([ink, null]);
    const glow = 'in(ink, gaussian(grown(in(gaussian(SourceGraphic), window))))';
    const kept = 'in(gaussian(SourceGraphic), window)';
    expect(written(graphOf([KEPT, GLOW]))).toBe(`[${glow} < ${kept}]`);
  });

  it('refuses a graph that reads what nothing before it makes', () => {
    const lost = { op: 'offset', in: 'e7', result: 'e8', dx: 1, dy: 1 } as const;
    expect(() => filterRegion([lost], BOX)).toThrow(
      expect.objectContaining({ code: 'EFFECT_INPUT', token: 'e7' }) as Error,
    );
  });

  /**
   * A graph as nested calls, from the picture it finishes back to what it is of: which effect is an
   * effect of which, and what lies over what.
   */
  function written(graph: FilterGraph): string {
    const steps = new Map(graph.map((step) => [step.result, step]));
    const of = (name: string): string => {
      const step = steps.get(name);
      if (step === undefined) return name;
      switch (step.op) {
        case 'merge':
          return `[${step.inputs.map(of).join(' < ')}]`;
        case 'flood':
          return step.within === null ? 'ink' : 'window';
        case 'composite':
          return `${step.operator}(${of(step.in)}, ${of(step.in2)})`;
        case 'spread':
          return `${step.by > 0 ? 'grown' : 'shrunk'}(${of(step.in)})`;
        default:
          return `${step.op}(${of(step.in)})`;
      }
    };
    return of(graph.at(-1)?.result ?? '');
  }
  it('paints the glow over the outer shadow, which is not the schema order', () => {
    const glow = 'in(ink, gaussian(grown(SourceGraphic)))';
    const lit = `[${glow} < SourceGraphic]`;
    // The shadow is of the glow too, as it is of all that is there before it (C16, `turn`).
    expect(written(graphOf([GLOW, SHADOW]))).toBe(`[in(ink, matrix(${lit})) < ${lit}]`);
    // Which is what the stacking probe saw: green over red in the band where a
    // 16pt glow and a 30pt shadow both fall.
    const stacking = finding<{ sequence: string[] }>('stacking');
    expect(stacking.sequence[0]).toBe('green');
    expect(stacking.sequence.at(-1)).toBe('red');
  });

  it('keeps that order however the file happens to list them', () => {
    // a:effectLst is an xsd:sequence, so a file cannot express an order anyway -
    // which is exactly why the order has to come from the renderer and be the
    // same either way round.
    const listed = [GLOW, SOFT, SHADOW, BLUR];
    expect(written(graphOf([...listed].reverse()))).toBe(written(graphOf(listed)));
  });

  it('softens the edges before it blurs, and glows and throws a shadow of what that leaves', () => {
    const rim = 'gaussian(shrunk(SourceGraphic))';
    const soft = `in(SourceGraphic, ${rim})`;
    expect(written(graphOf([SOFT]))).toBe(soft);
    expect(written(graphOf([SOFT, GLOW]))).toBe(`[in(ink, gaussian(grown(${rim}))) < ${soft}]`);
    expect(written(graphOf([SOFT, BLUR]))).toBe(`gaussian(${soft})`);
    const lit = `[in(ink, gaussian(grown(gaussian(${soft})))) < gaussian(${soft})]`;
    expect(written(graphOf([SOFT, BLUR, GLOW]))).toBe(lit);
    expect(written(graphOf([SOFT, BLUR, GLOW, SHADOW]))).toBe(`[in(ink, matrix(${lit})) < ${lit}]`);
  });

  it('blurs a shadow that has a radius, and no other', () => {
    const blursOf = (graph: FilterGraph) => graph.filter(({ op }) => op === 'gaussian').length;
    for (const [blurRad, blurs] of [
      [0, 0],
      [1, 1],
    ] as const) {
      const cast = { dist: 20000, blurRad };
      expect(blursOf(graphOf([plainShadow(cast)]))).toBe(blurs);
      expect(blursOf(innerShadowFilter([innerShadow(cast)], colorOf))).toBe(blurs);
    }
  });

  it('throws a preset shadow as far as dist and dir say, which is all of shdw1 (C4)', () => {
    const presets = finding<Record<string, { box: Box2 }>>('presetShadows');
    const block: Box = { x: 20, y: 20, w: 70, h: 60 };
    const preset: Effect = { kind: 'prstShdw', prst: 'shdw1', dist: 60, dir: 0, color: BLACK };
    const graph = effectFilter([preset], block, block, colorOf);
    expect(written(graph)).toBe('[in(ink, offset(SourceGraphic)) < SourceGraphic]');
    // PowerPoint's is seen from the block's right edge on.
    const { x, y, w, h } = filterRegion(graph, block);
    const seen = { x0: block.x + block.w, y0: y, x1: x + w, y1: y + h };
    expect(seen).toEqual(presets['prst-shdw1']?.box);
  });

  it('leaves the picture alone where nothing is asked of it', () => {
    expect(graphOf([])).toEqual([]);
    expect(graphOf([innerShadow({ dist: 20000 })])).toEqual([]);
    expect(innerShadowFilter([GLOW, SOFT, SHADOW], colorOf)).toEqual([]);
  });

  it('moves an edge in for a soft edge and out for a glow, by half the radius, before it blurs it', () => {
    const [less, rim] = graphOf([SOFT]);
    expect(less).toMatchObject({ op: 'spread', by: -27000, faded: 0 });
    expect(rim).toMatchObject({ op: 'gaussian', stdDeviation: 10000 });
    const [more, halo] = graphOf([GLOW]);
    expect(more).toMatchObject({ op: 'spread', by: 15000 * 0.9, faded: 0 });
    expect(halo).toMatchObject({ op: 'gaussian', stdDeviation: 5000 });
  });

  it('says how far the edge a glow is of is blurred already, which one that is cut is not', () => {
    const fadedOf = (...before: readonly Effect[]) =>
      graphOf([...before, GLOW]).findLast((step) => step.op === 'spread')?.faded;
    expect(fadedOf()).toBe(0);
    expect(fadedOf(SOFT)).toBe(30000);
    expect(fadedOf(BLUR)).toBe(30000);
    expect(fadedOf(SOFT, BLUR)).toBeCloseTo(30000 * Math.SQRT2, 6);
    expect(fadedOf(KEPT)).toBe(0);
    expect(fadedOf(SOFT, KEPT)).toBe(0);
  });

  it('leaves an inner shadow on the edge dir points at, and only within the shape', () => {
    const inner = innerShadow({ dist: 20000, dir: 5400000, blurRad: 30000 });
    const graph = innerShadowFilter([inner], colorOf);
    const moved = graph.find((step) => step.op === 'offset');
    expect(moved?.dx).toBeCloseTo(0, 6);
    expect(moved?.dy).toBeCloseTo(-20000, 6);
    expect(written(graph)).toBe(
      '[SourceGraphic < in(out(ink, gaussian(offset(SourceAlpha))), SourceAlpha)]',
    );
    // C4 saw it there, to the right and to the left of a box 200 points wide.
    const at = finding<Record<string, { peakAt: number }>>('innerShadow');
    expect(at['inner-dist']?.peakAt).toBeGreaterThan(100);
    expect(at['inner-dist180']?.peakAt).toBeLessThan(100);
  });
});

/* -------------------------------------------------------------------------- */
/* what PowerPoint refuses                                                    */
/* -------------------------------------------------------------------------- */

describe('what PowerPoint refuses', () => {
  it('refuses thirteen of the fifteen hostile probes', () => {
    const refusals =
      finding<Record<string, { opened: boolean; repaired: boolean | null }>>('refusals');
    const accepted = Object.entries(refusals)
      .filter(([, v]) => v.opened && v.repaired === false)
      .map(([k]) => k)
      .sort();
    expect(accepted).toEqual(['h-dashempty', 'h-dashzero']);
    expect(Object.keys(refusals)).toHaveLength(15);
  });

  it('validates the stroke vocabulary far more strictly than the fill one', () => {
    const refusals =
      finding<Record<string, { opened: boolean; repaired: boolean | null }>>('refusals');
    // Every enumeration - dash name, cap, compound, alignment, line-end type and
    // line-end size - is refused when it is out of range.
    for (const id of ['h-dashbad', 'h-capbad', 'h-cmpdbad', 'h-algnbad', 'h-endbad', 'h-endsize']) {
      expect(refusals[id]!.repaired, id).toBe(true);
    }
  });

  it('accepts an empty custDash and a zero-length segment', () => {
    // Both of which a renderer therefore has to cope with, and neither of which
    // the schema forbids.
    expect(probe('h-dashempty').repaired).toBe(false);
    expect(probe('h-dashzero').repaired).toBe(false);
    expect(dashSegments({ kind: 'custom', stops: [] })).toEqual([]);
  });
});

/* -------------------------------------------------------------------------- */
/* a:prstShdw, recorded rather than modelled                                  */
/* -------------------------------------------------------------------------- */

describe('a:prstShdw', () => {
  it('records all twenty presets PowerPoint writes', () => {
    const presets = finding<Record<string, { box: unknown; w: number | null }>>('presetShadows');
    expect(Object.keys(presets)).toHaveLength(20);
    for (const [id, record] of Object.entries(presets)) {
      expect(record.box, id).not.toBeNull();
    }
  });

  it('is not simply an outer shadow under another name', () => {
    const presets =
      finding<Record<string, { w: number | null; h: number | null }>>('presetShadows');
    // The shape is 70 x 60pt. A plain offset shadow would show a 60 x 60pt
    // sliver; several of these are stretched, squashed or skewed instead.
    const shapes = new Set(Object.values(presets).map((p) => `${String(p.w)}x${String(p.h)}`));
    expect(shapes.size).toBeGreaterThan(5);
  });
});

/* -------------------------------------------------------------------------- */
/* helpers                                                                    */
/* -------------------------------------------------------------------------- */

function blankLine(): Line {
  return {
    w: null,
    cap: null,
    cmpd: null,
    algn: null,
    fill: null,
    dash: null,
    join: null,
    headEnd: null,
    tailEnd: null,
  };
}

function plainShadow(
  options: {
    blurRad?: number;
    dist?: number;
    dir?: number;
    sx?: number;
    sy?: number;
    kx?: number;
    ky?: number;
    algn?: 'tl' | 't' | 'tr' | 'l' | 'ctr' | 'r' | 'bl' | 'b' | 'br';
  } = {},
): OuterShadow {
  return {
    kind: 'outerShdw',
    blurRad: options.blurRad ?? 0,
    dist: options.dist ?? 0,
    dir: options.dir ?? 0,
    sx: options.sx ?? 100000,
    sy: options.sy ?? 100000,
    kx: options.kx ?? 0,
    ky: options.ky ?? 0,
    algn: options.algn ?? DEFAULT_SHADOW_ALIGN,
    rotWithShape: false,
    color: { space: 'rgb', hex: '000000', transforms: [] } as unknown as Color,
  };
}

/* Referenced so the constants above are not silently unused. */
void unpack;
void AH_W;
void JOIN_W;
void CMPD_W;
