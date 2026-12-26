/** Line ends against C13's outlines, C4's silhouettes and F2's pens; ADR 0071. */

import { describe, expect, it } from 'vitest';

import measured from '../../../../corpus/ground-truth/line-ends/figures.json' with { type: 'json' };
import lines from '../../../../corpus/ground-truth/lines.json' with { type: 'json' };
import zoom from '../../../../corpus/ground-truth/zoom.json' with { type: 'json' };
import { PaintError } from '../errors.js';
import { zoomCases } from '../testing/zoom.js';
import {
  headPens,
  LINE_END_SIZES,
  LINE_END_TYPES,
  lineHead,
  MIN_FILLED_PEN,
  MIN_HEAD_PEN,
  type HeadCorner,
  type LineHead,
} from './ends.js';
import { devicePen, EMU_PER_POINT, type LineEnd } from './line.js';

interface Probe {
  readonly id: string;
  readonly xml: string;
  /** Each figure by its corners' coordinates, in points from the shape's corner. */
  readonly painted: readonly (readonly number[])[];
}

const PROBES: readonly Probe[] = measured.probes;
/** The export draws on a 0.12 pt grid. */
const WITHIN = 0.13;

/** The one line end a probe writes, and its width in points. */
function writtenIn({ id, xml }: Probe): { end: LineEnd; w: number; at: 'head' | 'tail' } {
  const [, at, type, w, len] =
    /<a:(head|tail)End type="(\w+)" w="(\w+)" len="(\w+)"\/>/.exec(xml) ?? [];
  const width = /<a:ln w="(\d+)"/.exec(xml)?.[1];
  if (type === undefined || width === undefined) throw new Error(`${id} has no line end`);
  const end = { type, w, len } as LineEnd;
  return { end, w: Number(width) / EMU_PER_POINT, at: at === 'head' ? 'head' : 'tail' };
}

const headOf = (end: LineEnd, w: number): LineHead => {
  const width = w * EMU_PER_POINT;
  const head = lineHead(end, headPens(width, width, null), width);
  if (head === null) throw new Error(`no head of type ${end.type}`);
  return head;
};

/**
 * A head's own corners in points back from the line's end: an oval's four sides, an arrow's inked
 * ones.
 */
function cornersOf({ figure }: LineHead): HeadCorner[] {
  const inPoints = (corners: readonly HeadCorner[]): HeadCorner[] =>
    corners.map(([back, side]) => [back / EMU_PER_POINT, side / EMU_PER_POINT]);
  if (figure.kind === 'polygon') return inPoints(figure.corners);
  if (figure.kind === 'ellipse') {
    const { along, across } = figure;
    return inPoints([
      [along, 0],
      [0, across],
      [-along, 0],
      [0, -across],
    ]);
  }
  const [upper, corner] = figure.corners as [HeadCorner, HeadCorner];
  const [arm, spread] = [upper[0] - corner[0], upper[1]];
  const half = figure.width / 2 / Math.hypot(arm, spread);
  // Its mitre reaches the line's end; each arm ends square to itself, its round cap past that.
  const sides = [1, -1].flatMap((side): HeadCorner[] => [
    [upper[0] - spread * half, side * (spread + arm * half)],
    [upper[0] + spread * half, side * (spread - arm * half)],
  ]);
  return inPoints([[0, 0], ...sides]);
}

describe('a head', () => {
  /** The heads alone at an end of a straight line 150 points long. */
  const straight = PROBES.filter(({ id }) => /^(h|p|j)-/.test(id));

  it('has the corners PowerPoint gives it, at every type, size and width measured', () => {
    expect(straight).toHaveLength(60);
    const stray = straight.flatMap((probe) => {
      const { end, w } = writtenIn(probe);
      const outline = probe.painted.at(-1) ?? [];
      return cornersOf(headOf(end, w))
        .filter(([back, side]) =>
          outline.every((x, i) => {
            if (i % 2 === 1) return true;
            const y = outline[i + 1] ?? NaN;
            return Math.max(Math.abs(150 - back - x), Math.abs(side - y)) > WITHIN;
          }),
        )
        .map(([back, side]) => `${probe.id}: ${back.toFixed(2)}, ${side.toFixed(2)}`);
    });
    expect(stray).toEqual([]);
  });

  it('stops its line where PowerPoint does, at either end', () => {
    const cut = PROBES.filter(({ id }) => /^(h|p|j|u-(triangle|stealth|arrow))-/.test(id));
    const stray = cut.flatMap((probe) => {
      const { end, w, at } = writtenIn(probe);
      const xs = (probe.painted[0] ?? []).filter((_, i) => i % 2 === 0);
      const seen = at === 'head' ? Math.min(...xs) : 150 - Math.max(...xs);
      const mine = headOf(end, w).cut / EMU_PER_POINT;
      return Math.abs(seen - mine) <= WITHIN
        ? []
        : [`${probe.id}: ${String(mine)}, ${String(seen)}`];
    });
    expect(cut).toHaveLength(69);
    expect(stray).toEqual([]);
  });

  it('is alike on both sides of its line', () => {
    for (const type of LINE_END_TYPES.filter((one) => one !== 'none')) {
      const { figure } = headOf({ type, w: 'lg', len: 'sm' }, 4);
      if (figure.kind === 'ellipse') continue;
      const corners = (turn: 1 | -1): string[] =>
        figure.corners.map(([back, side]) => `${String(back)}, ${String(turn * side)}`).sort();
      expect(corners(1), type).toEqual(corners(-1));
    }
  });

  it('takes nothing of its line as a diamond or an oval', () => {
    for (const type of ['diamond', 'oval'] as const) {
      expect(headOf({ type, w: 'lg', len: 'sm' }, 4).cut, type).toBe(0);
    }
  });

  it('is stroked to a point in whole hundredths of its pen as an open arrow', () => {
    // C13's pictures (`corner`), by `@len` and then by `@w`: the V's corner back from the line's
    // end.
    const seen = [
      [0.94, 0.76, 0.64],
      [1.3, 0.99, 0.78],
      [1.87, 1.38, 1.03],
    ];
    const pen = 4 * EMU_PER_POINT;
    const cuts = LINE_END_SIZES.map((len) =>
      LINE_END_SIZES.map((w) => headOf({ type: 'arrow', w, len }, 4).cut / pen),
    );
    cuts.forEach((row, i) => {
      row.forEach((cut, j) => expect(cut).toBeCloseTo(seen[i]?.[j] ?? NaN, 9));
    });
  });

  it('hides more of its line only as a stealth, and only where it is the wider of the two', () => {
    for (const type of LINE_END_TYPES.filter((one) => one !== 'none')) {
      for (const len of LINE_END_SIZES) {
        for (const w of LINE_END_SIZES) {
          for (const width of [0.75, 2, 6]) {
            const { figure, cut, hidden } = headOf({ type, w, len }, width);
            const name = `${type} ${len} ${w} ${String(width)}`;
            if (type !== 'stealth' || figure.kind !== 'polygon') {
              expect(hidden, name).toBe(0);
              continue;
            }
            const [, [length, half] = [NaN, NaN]] = figure.corners;
            // How far back from its point the head is as wide as the line.
            const narrow = ((width * EMU_PER_POINT) / 2 / half) * length;
            expect(narrow, name).toBeLessThanOrEqual(cut);
            expect(cut - hidden, name).toBeCloseTo((cut + narrow) / 2, 6);
          }
        }
      }
    }
  });

  it('is drawn from the pen of a filled one, and stops its line as the narrower one does', () => {
    const [line, filled] = [MIN_HEAD_PEN, 1.5 * MIN_HEAD_PEN];
    for (const type of LINE_END_TYPES.filter((one) => one !== 'none')) {
      const end = { type, w: 'med', len: 'med' } as const;
      const [narrow, mixed, wide] = [
        lineHead(end, { line, filled: line }, MIN_FILLED_PEN),
        lineHead(end, { line, filled }, MIN_FILLED_PEN),
        lineHead(end, { line: filled, filled }, MIN_FILLED_PEN),
      ];
      const figure = type === 'arrow' ? narrow?.figure : wide?.figure;
      expect(mixed, type).toEqual({ ...narrow, figure });
      expect(wide?.figure, type).not.toEqual(narrow?.figure);
    }
  });

  it('is centred on the end of the line as a diamond or an oval, and points at it as any other', () => {
    const anchors = lines.findings.headAnchors as Readonly<Record<string, string>>;
    for (const type of LINE_END_TYPES.filter((one) => one !== 'none')) {
      const backs = cornersOf(headOf({ type, w: 'med', len: 'med' }, 8)).map(([back]) => back);
      const past = -Math.min(...backs);
      expect(past > 0.01, type).toBe(anchors[type] === 'centre');
      if (past > 0.01) expect(past).toBeCloseTo(Math.max(...backs), 6);
    }
  });

  it('is as long and as wide as the silhouettes C4 read off pixels, but for the open arrow', () => {
    const heads = lines.findings.arrowheads as Readonly<
      Record<string, { readonly length: number; readonly width: number }>
    >;
    // Read at sixteen pixels to the line's width; a point is under a pixel wide for its last two.
    const pixel = 1 / 16;
    for (const type of ['triangle', 'stealth', 'diamond', 'oval']) {
      for (const len of LINE_END_SIZES) {
        for (const w of LINE_END_SIZES) {
          const corners = cornersOf(headOf({ type, w, len }, 8));
          const [backs, sides] = [corners.map(([back]) => back), corners.map(([, side]) => side)];
          const seen = heads[`${type}-l${len}-w${w}`];
          const long = (Math.max(...backs) - Math.min(...backs)) / 8;
          const wide = (Math.max(...sides) - Math.min(...sides)) / 8;
          const off = [long - (seen?.length ?? NaN), wide - (seen?.width ?? NaN)] as const;
          expect(Math.abs(off[0]), `${type} ${len} ${w}`).toBeLessThanOrEqual(2 * pixel);
          expect(Math.abs(off[1]), `${type} ${len} ${w}`).toBeLessThanOrEqual(4 * pixel);
        }
      }
    }
  });

  it('is none for no line end and for one of type none, and an error for a type or size of no other', () => {
    const pens = headPens(12700, 12700, null);
    expect(lineHead(null, pens, 12700)).toBeNull();
    expect(lineHead({ type: 'none', w: 'med', len: 'med' }, pens, 12700)).toBeNull();
    const refused = (end: unknown): string | null => {
      try {
        lineHead(end as LineEnd, pens, 12700);
        return null;
      } catch (error) {
        return error instanceof PaintError ? error.code : null;
      }
    };
    expect(refused({ type: 'chevron', w: 'med', len: 'med' })).toBe('LINE_END_UNKNOWN');
    expect(refused({ type: 'triangle', w: 'xl', len: 'med' })).toBe('LINE_END_SIZE');
    expect(refused({ type: 'arrow', w: 'med', len: 'toString' })).toBe('LINE_END_SIZE');
  });
});

describe('the pens a head is sized from', () => {
  const cases = zoomCases('marker');
  /** The probes' heads are lg: five pens across, read as the ink's height at the back. */
  const headPx = (widthPt: number, scale: number): number => {
    const width = widthPt * EMU_PER_POINT;
    const { line } = headPens(width, devicePen(width, scale).width, scale);
    return (5 * line * scale) / EMU_PER_POINT;
  };

  it('are two points at or under two, else the drawn stroke, 49 of 49', () => {
    expect(cases).toHaveLength(49);
    for (const { widthPt, scale, seen } of cases) {
      const off = Math.abs((seen.boxH ?? NaN) - headPx(widthPt, scale));
      expect(off).toBeLessThanOrEqual(zoom.boxTolerancePx);
    }
    expect(zoom.findings.markerOnHairline).toBe('M8');
    // Below two points it is two points unrounded: 12.5 px at 1.25 px/pt, where whole pixels say
    // 15.
    expect(headPx(0, 1.25)).toBe(12.5);
    // And never under a device pixel: five pixels at 240 wide, where two points is half of one.
    expect(headPx(0, 0.25)).toBe(5);
    // Above two points it is the drawn stroke: 2.5 pt at 960 wide is three pixels, so fifteen.
    expect(headPx(2.5, 1)).toBe(15);
  });

  it('are two points or the width where no device is named', () => {
    const [least, wide] = [MIN_HEAD_PEN, 3 * EMU_PER_POINT];
    expect(headPens(0, 0, null)).toEqual({ line: least, filled: least });
    expect(headPens(wide, wide, null)).toEqual({ line: wide, filled: wide });
  });

  it('are more for a filled head on a line one pixel wide, where that is under two units', () => {
    const widened = (scale: number, pixels = 1): number => {
      const { line, filled } = headPens(3175, (pixels * EMU_PER_POINT) / scale, scale);
      expect(line).toBe(MIN_HEAD_PEN);
      return filled / line;
    };
    // C12's "a-slant-0.25" (`corpus/ground-truth/table-pixels/heads.json`): a pixel at 3840 wide
    // is 3175 EMU, and two units are 3355.4432.
    expect(widened(4)).toBeCloseTo(3355.4432 / 3175, 9);
    expect(widened(16)).toBeCloseTo((4 * 3355.4432) / 3175, 9);
    expect([1, 2, 3.75].map((scale) => widened(scale))).toEqual([1, 1, 1]);
    expect(widened(4, 2)).toBe(1);
  });

  it('are none of the seven readings that scale from the nominal or the drawn width alone', () => {
    const losers = zoom.candidates.marker.filter((score) => score.model !== 'M8');
    expect(losers).toHaveLength(7);
    for (const score of losers) expect(score.fits).toBeLessThan(score.of);
  });
});
