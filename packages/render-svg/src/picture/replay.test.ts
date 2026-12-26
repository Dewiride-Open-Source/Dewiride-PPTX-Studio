/** Every border C15 had PowerPoint draw, drawn again from its picture's markup; ADR 0071. */

import { describe, expect, it } from 'vitest';

import measured from '../../../../corpus/ground-truth/picture-borders.json' with { type: 'json' };
import type { SvgNode } from '../node.js';
import { slideNode } from '../slide.js';
import { isElement, numbers, type Point } from '../testing/figures.js';
import { tallyOf } from '../testing/findings.js';
import { slideOf } from '../testing/sheet.js';
import { EMU_PER_POINT } from '../transform.js';

interface Probe {
  readonly id: string;
  readonly asks: string;
  readonly xml: string;
  /** The way of a side of next to nothing where a run begins, which is not drawn here. */
  readonly leaves?: readonly number[];
  /** Each ring by its corners' coordinates, in points from the picture's corner. */
  readonly rings: readonly (readonly number[])[];
}

const PROBES: readonly Probe[] = measured.probes;
/** The slide and how many pixels wide it was exported. */
const SLIDE = { cx: 12192000, cy: 6858000 };
const WIDTH = 1920;

/** The export draws on a 0.12 pt grid. */
const WITHIN = 0.13;

type Ring = readonly Point[];

const pointsOf = (flat: readonly number[]): Ring =>
  flat.flatMap((x, i): Point[] => (i % 2 === 0 ? [[x, flat[i + 1] ?? NaN]] : []));

const bordersIn = (node: SvgNode): readonly string[] => {
  if (!isElement(node)) return [];
  const own = node.attrs['data-band'] === 'out' ? [String(node.attrs['d'])] : [];
  return [...own, ...node.children.flatMap(bordersIn)];
};

/** The rings a picture's borders are drawn along here. */
const drawn = (xml: string): readonly Ring[] =>
  bordersIn(slideNode(slideOf(xml), SLIDE, { idPrefix: 'e', width: WIDTH }).node)
    .flatMap((d) => d.split(/(?=M)/))
    .map((d) => pointsOf(numbers(d)).map(([x, y]) => [x / EMU_PER_POINT, y / EMU_PER_POINT]));

function offSide([x, y]: Point, [ax, ay]: Point, [bx, by]: Point): number {
  const [dx, dy] = [bx - ax, by - ay];
  const long = dx * dx + dy * dy;
  const t = long === 0 ? 0 : Math.max(0, Math.min(1, ((x - ax) * dx + (y - ay) * dy) / long));
  return Math.hypot(ax + t * dx - x, ay + t * dy - y);
}

const offRing = (point: Point, ring: Ring): number =>
  Math.min(...ring.map((from, i) => offSide(point, from, ring[(i + 1) % ring.length] ?? from)));
const offCorners = ([x, y]: Point, ring: Ring): number =>
  Math.min(...ring.map(([u, v]) => Math.hypot(u - x, v - y)));

/** How far the furthest corner of a probe's rings, here or there, is from the other's. */
function offBy({ asks, xml, rings }: Probe): number {
  const [mine, theirs] = [drawn(xml), rings.map(pointsOf)];
  if (mine.length !== theirs.length) return Infinity;
  // Where an arc is cut is told by where its chords end.
  const off = asks === 'arcs' ? offCorners : offRing;
  return Math.max(
    ...mine.flatMap((ring, i) => {
      const other = theirs[i] ?? [];
      return [...ring.map((at) => off(at, other)), ...other.map((at) => off(at, ring))];
    }),
  );
}

describe("a picture's border", () => {
  it.each([...new Set(PROBES.map(({ asks }) => asks))])(
    'goes along the outline PowerPoint draws in every probe of "%s"',
    (question) => {
      const stray = PROBES.filter(({ asks, leaves }) => asks === question && leaves === undefined)
        .map((probe) => [probe.id, offBy(probe)] as const)
        .filter(([, off]) => !(off <= WITHIN))
        .map(([id, off]) => `${id}: ${off.toFixed(3)} off`);
      expect(stray).toEqual([]);
    },
  );

  it("has no corner where PowerPoint's arithmetic leaves a side of next to nothing", () => {
    const left = PROBES.filter(({ leaves }) => leaves !== undefined);
    expect(left).toHaveLength(12);
    for (const probe of left) {
      expect(offBy(probe), probe.id).toBeGreaterThan(WITHIN);
      expect(offBy(probe), probe.id).toBeLessThan(5);
    }
  });

  it('is told from every rival reading of it', () => {
    expect(tallyOf(measured.findings)).toEqual({ questions: 7, rivals: 17, open: [] });
  });
});
